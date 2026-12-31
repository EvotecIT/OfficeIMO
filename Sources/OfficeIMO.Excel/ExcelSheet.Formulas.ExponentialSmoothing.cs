namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsSmoothingForecast(string function) =>
            function is "FORECAST.ETS" or "FORECAST.ETS.CONFINT" or "FORECAST.ETS.SEASONALITY" or "FORECAST.ETS.STAT";

        /// <summary>Calculates the FORECAST.ETS functions, which continue a series with exponential smoothing.</summary>
        private bool TryEvaluateSmoothingForecast(string function, string args, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(args, preserveEmpty: true);
            bool hasTarget = function is "FORECAST.ETS" or "FORECAST.ETS.CONFINT";
            int series = hasTarget ? 1 : 0;
            // The confidence level, or the number of the statistic.
            int extra = function is "FORECAST.ETS.CONFINT" or "FORECAST.ETS.STAT" ? 1 : 0;
            int seasonality = function == "FORECAST.ETS.SEASONALITY" ? 0 : 1;
            int options = series + 2 + extra;
            int required = function == "FORECAST.ETS.STAT" ? options : series + 2;
            if (tokens.Count < required || tokens.Count > options + seasonality + 2
                || string.IsNullOrWhiteSpace(tokens[series]) || string.IsNullOrWhiteSpace(tokens[series + 1])) return false;

            FormulaArgumentValue error = default;
            bool Read(int index, double omitted, out double value) {
                value = omitted;
                if (index >= tokens.Count || string.IsNullOrWhiteSpace(tokens[index])) return true;
                if (!TryFinancialScalar(tokens[index], out value, out FormulaArgumentValue valueError)) return false;
                if (!error.IsError) error = valueError;
                return true;
            }

            double target = 0, special = 0, season = 1;
            int budget = MaxResolvedFormulaRangeCells;
            if (hasTarget && !Read(0, 0, out target)
                || extra != 0 && !Read(series + 2, function == "FORECAST.ETS.STAT" ? 1 : 0.95, out special)
                || seasonality != 0 && !Read(options, 1, out season)
                || !Read(options + seasonality, 1, out double completion)
                || !Read(options + seasonality + 1, 1, out double aggregation)
                || !TryReadForecastSeries(tokens[series], ref budget, out IReadOnlyList<FormulaArgumentValue> data)
                || !TryReadForecastSeries(tokens[series + 1], ref budget, out IReadOnlyList<FormulaArgumentValue> timeline)) return false;
            if (!error.IsError && _formulaReferenceError.IsError) error = _formulaReferenceError;
            if (error.IsError) { result = error; return true; }
            if (data.Count != timeline.Count) { result = FormulaArgumentValue.Error("#N/A"); return true; }
            if (season < 0 || season != Math.Floor(season) || completion is not (0 or 1)
                || aggregation < 1 || aggregation > 7 || aggregation != Math.Floor(aggregation)
                || function == "FORECAST.ETS.CONFINT" && !(special >= 0 && special < 1)
                || function == "FORECAST.ETS.STAT" && !(special >= 1 && special <= 8 && special == Math.Floor(special))) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }

            var times = new List<double>(data.Count);
            var values = new List<double>(data.Count);
            for (int index = 0; index < data.Count; index++) {
                FormulaArgumentValue value = data[index], time = timeline[index];
                if (value.IsUnresolvedFormula || time.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache || time.IsUnevaluatedFormulaCache) return false;
                if (value.IsError || time.IsError) { result = value.IsError ? value : time; return true; }
                if (!IsStatisticalNumber(value) || !IsStatisticalNumber(time)) continue;
                values.Add(value.Number!.Value);
                times.Add(time.Number!.Value);
            }
            int dateOffset = _excelDocument.DateSystem == ExcelDateSystem.NineteenFour ? (int)ExcelDateSystemConverter.Date1904OffsetDays : 0;
            FormulaForecastSeries? evenSeries = FormulaForecastSeries.Create(times, values, completion == 1, (int)aggregation, dateOffset, out string? seriesError);
            // Without an error the series is one whose step Excel may take differently, so the stored result stays.
            if (evenSeries == null) {
                if (seriesError != null) result = FormulaArgumentValue.Error(seriesError);
                return seriesError != null;
            }

            double[] points = evenSeries.Values;
            // A power of two keeps every digit, and the squares of very large or small values stay in range.
            double largest = points.Max(static point => Math.Abs(point));
            if (!IsFinite(largest)) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
            double scale = largest == 0 ? 1 : Math.Pow(2, Math.Floor(Math.Log(largest, 2)));
            points = Array.ConvertAll(points, point => point / scale);
            double? number;
            if (function == "FORECAST.ETS.STAT" && special == 8) number = evenSeries.StepSize;
            else {
                int? period = season == 1 ? FormulaForecastModel.FindSeason(points) : FormulaForecastModel.UsableSeason(points.Length, season);
                if (period == null) return false;
                if (function == "FORECAST.ETS.SEASONALITY") number = period;
                else {
                    var model = new FormulaForecastModel(points, FormulaForecastModel.UsableSeason(points.Length, period.Value) ?? 0);
                    if (model.HasUncertainTrend && (hasTarget || special == 2)) return false;
                    number = function switch {
                        "FORECAST.ETS" => scale * model.Forecast(evenSeries.StepsAfterLast(target)),
                        "FORECAST.ETS.CONFINT" => scale * model.ConfidenceInterval(evenSeries.StepsAfterLast(target), special),
                        _ => (special is 6 or 7 ? scale : 1) * model.Statistic((int)special)
                    };
                }
            }
            if (number == null) return false;
            result = IsFinite(number.Value) ? FormulaArgumentValue.FromNumber(number.Value) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }
    }
}
