namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateCompatibilityStatistic(string function, string arguments, out double result, out FormulaArgumentValue error) {
            result = 0;
            error = default;
            if (string.IsNullOrWhiteSpace(arguments)) return false;
            var tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (function is "STDEV" or "STDEVP" or "VAR" or "VARP") {
                return TryEvaluateCompatibilityVariance(function, tokens, out result, out error);
            }

            int maximum = function is "FORECAST" or "PERCENTRANK" or "RANK" ? 3 : 2;
            if (tokens.Count < 2 || tokens.Count > maximum || (function == "FORECAST" && tokens.Count != 3)) return false;
            int numberIndex = function is "FORECAST" or "RANK" ? 0 : 1;
            if (!TryFinancialScalar(tokens[numberIndex], out double number, out FormulaArgumentValue numberError)) return false;

            int dataIndex = numberIndex == 0 ? 1 : 0;
            if (!TryEvaluateArrayValue(tokens[dataIndex], 0, out FormulaArrayValue data, preserveScalarValue: true)) return false;
            if (function == "FORECAST")
                return TryEvaluateCompatibilityForecast(tokens[2], number, data, numberError, out result, out error);
            var numbers = new List<double>(data.Values.Length);
            if (!TryCollectCompatibilityNumbers(data.Values, numbers, out FormulaArgumentValue dataError)) return false;

            double selector = function == "PERCENTRANK" ? 3 : 0;
            FormulaArgumentValue selectorError = default;
            if (tokens.Count == 3 && !string.IsNullOrWhiteSpace(tokens[2])
                && !TryFinancialScalar(tokens[2], out selector, out selectorError)) return false;
            error = numberIndex == 0 && numberError.IsError ? numberError
                : dataError.IsError ? dataError : numberError.IsError ? numberError : selectorError;
            if (error.IsError) return false;

            if (function is "PERCENTILE" or "QUARTILE") {
                double position = function == "QUARTILE" ? Math.Truncate(number) / 4d : number;
                if (numbers.Count == 0 || position < 0 || position > 1)
                    return CompatibilityStatisticError("#NUM!", out error);
                result = CalculatePercentileInclusive(numbers, position);
            } else if (function == "PERCENTRANK") {
                if (selector < 1) return CompatibilityStatisticError("#NUM!", out error);
                if (Math.Truncate(selector) > 308) return CompatibilityStatisticError("#DIV/0!", out error);
                if (numbers.Count == 1 && numbers[0] == number) {
                    result = 1;
                    return true;
                }
                if (numbers.Count < 2 || !TryEvaluatePercentRankInclusive(numbers, number, null, out result))
                    return CompatibilityStatisticError("#N/A", out error);
                result = RoundDirectionalAtDigits(result, (int)Math.Min(selector, 15), awayFromZero: false);
            } else {
                if (!numbers.Contains(number)) return CompatibilityStatisticError("#N/A", out error);
                result = 1 + (selector == 0 ? numbers.Count(value => value > number) : numbers.Count(value => value < number));
            }
            return IsFinite(result) || CompatibilityStatisticError("#NUM!", out error);
        }

        private bool TryEvaluateCompatibilityVariance(string function, IReadOnlyList<string> tokens,
            out double result, out FormulaArgumentValue error) {
            result = 0;
            error = default;
            if (tokens.Count == 0 || tokens.Count > 255) return false;
            var numbers = new List<double>();
            int budget = MaxResolvedFormulaRangeCells;
            FormulaArgumentValue pendingError = default;
            foreach (string token in tokens) {
                if (string.IsNullOrWhiteSpace(token)) {
                    numbers.Add(0);
                } else if (TryResolveFormulaRange(token, out var values, ref budget, out bool isReference)) {
                    if (!TryCollectCompatibilityNumbers(values, numbers, out FormulaArgumentValue rangeError)) return false;
                    if (!pendingError.IsError) pendingError = _formulaReferenceError.IsError ? _formulaReferenceError : rangeError;
                } else {
                    if (isReference || !TryFinancialScalar(token, out double value, out FormulaArgumentValue scalarError)) return false;
                    if (!pendingError.IsError) pendingError = scalarError;
                    if (!scalarError.IsError) numbers.Add(value);
                }
            }
            error = pendingError;
            if (error.IsError) return false;

            bool sample = function is "STDEV" or "VAR";
            if (numbers.Count < (sample ? 2 : 1)) return CompatibilityStatisticError("#DIV/0!", out error);
            result = CalculateVariance(numbers, sample);
            // Excel underflows a subnormal variance to zero before taking its square root.
            const double smallestNormal = 2.2250738585072014E-308;
            if (result < smallestNormal) result = 0;
            if (function is "STDEV" or "STDEVP") result = Math.Sqrt(result);
            return IsFinite(result) || CompatibilityStatisticError("#NUM!", out error);
        }

        private bool TryEvaluateCompatibilityForecast(string xArgument, double x, FormulaArrayValue data,
            FormulaArgumentValue numberError, out double result, out FormulaArgumentValue error) {
            result = 0;
            error = default;
            if (!TryEvaluateArrayValue(xArgument, 0, out FormulaArrayValue predictors, preserveScalarValue: true)
                || data.Values.Length + predictors.Values.Length > MaxResolvedFormulaRangeCells) return false;
            if (numberError.IsError) { error = numberError; return false; }
            if (data.Values.Length != predictors.Values.Length) return CompatibilityStatisticError("#N/A", out error);
            FormulaArgumentValue pendingError = default;
            var knownX = new List<double>(data.Values.Length);
            var knownY = new List<double>(data.Values.Length);
            for (int i = 0; i < data.Values.Length; i++) {
                FormulaArgumentValue yValue = data.Values[i], xValue = predictors.Values[i];
                if (yValue.IsUnresolvedFormula || xValue.IsUnresolvedFormula || yValue.IsUnevaluatedFormulaCache
                    || xValue.IsUnevaluatedFormulaCache) return false;
                if (yValue.IsError || xValue.IsError) {
                    if (!pendingError.IsError) pendingError = yValue.IsError ? yValue : xValue;
                    continue;
                }
                if (yValue.IsBoolean || xValue.IsBoolean || !yValue.IsNumericAggregateValue || !xValue.IsNumericAggregateValue) continue;
                knownY.Add(yValue.Number!.Value);
                knownX.Add(xValue.Number!.Value);
            }
            error = pendingError;
            if (error.IsError) return false;
            if (knownX.Count == 0) return CompatibilityStatisticError("#N/A", out error);
            if (knownX.All(value => value == knownX[0])) return CompatibilityStatisticError("#DIV/0!", out error);
            if (!TryCalculateLinearRegression(knownX, knownY, out double slope, out double intercept, out _, requireCorrelation: false))
                return CompatibilityStatisticError("#NUM!", out error);
            result = intercept + slope * x;
            return IsFinite(result) || CompatibilityStatisticError("#NUM!", out error);
        }

        private static bool TryCollectCompatibilityNumbers(IReadOnlyList<FormulaArgumentValue> values,
            List<double> numbers, out FormulaArgumentValue error) {
            error = default;
            foreach (FormulaArgumentValue value in values) {
                if (value.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache) return false;
                if (value.IsError && !error.IsError) error = value;
                if (!value.IsBoolean && value.IsNumericAggregateValue) numbers.Add(value.Number!.Value);
            }
            return true;
        }

        private static bool CompatibilityStatisticError(string code, out FormulaArgumentValue error) {
            error = FormulaArgumentValue.Error(code);
            return false;
        }
    }
}
