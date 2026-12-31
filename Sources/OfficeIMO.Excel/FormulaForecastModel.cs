namespace OfficeIMO.Excel {
    /// <summary>
    /// Additive exponential smoothing with a level, a trend and a season, fitted the way Excel's FORECAST.ETS functions do:
    /// the smoothing parameters come from a fixed list, and the ones with the smallest error on the series are used.
    /// </summary>
    internal sealed class FormulaForecastModel {
        private const double LeastTrend = 0.001;
        /// <summary>What Excel shows for the season parameter of a series without a season.</summary>
        private const double NoSeason = 2.220446049250313e-16;

        private static readonly Parameters ShortSeries = new Parameters(0.1, 0.099, 0);

        // The first one wins when a series fits exactly.
        private static readonly Parameters[] Trends = {
            new(0.9, 0.001, 0), new(0.002, 0.001, 0), new(0.1, 0.001, 0), new(0.1, 0.099, 0), new(0.126, 0.001, 0),
            new(0.126, 0.125, 0), new(0.166667, 0.0833333, 0), new(0.25, 0.001, 0), new(0.25, 0.249, 0), new(0.5, 0.001, 0),
            new(0.5, 0.25, 0), new(0.5, 0.499, 0), new(0.666667, 0.166667, 0), new(0.666667, 0.5, 0), new(0.75, 0.001, 0),
            new(0.75, 0.749, 0), new(0.9, 0.899, 0), new(0.998, 0.099, 0), new(0.998, 0.249, 0), new(0.998, 0.499, 0),
            new(0.998, 0.749, 0), new(0.998, 0.899, 0)
        };

        private static readonly Parameters[] Seasons = {
            new(0.751, 0.001, 0.001), new(0.002, 0.001, 0.125), new(0.002, 0.001, 0.25), new(0.002, 0.001, 0.5),
            new(0.002, 0.001, 0.75), new(0.1, 0.001, 0.899), new(0.1, 0.099, 0.899), new(0.126, 0.001, 0.001),
            new(0.126, 0.125, 0.001), new(0.166667, 0.0833333, 0.0833333), new(0.25, 0.001, 0.749), new(0.251, 0.001, 0.001),
            new(0.251, 0.001, 0.25), new(0.251, 0.25, 0.001), new(0.251, 0.25, 0.25), new(0.333333, 0.166667, 0.166667),
            new(0.333333, 0.166667, 0.5), new(0.5, 0.001, 0.499), new(0.5, 0.25, 0.001), new(0.5, 0.25, 0.25),
            new(0.5, 0.499, 0.499), new(0.501, 0.001, 0.001), new(0.501, 0.5, 0.001), new(0.666667, 0.166667, 0.166667),
            new(0.666667, 0.5, 0.166667), new(0.75, 0.001, 0.249), new(0.75, 0.749, 0.249), new(0.751, 0.75, 0.001),
            new(0.833333, 0.0833333, 0.0833333), new(0.833333, 0.75, 0.0833333), new(0.9, 0.001, 0.099), new(0.9, 0.899, 0.099),
            new(0.998, 0.099, 0.001), new(0.998, 0.249, 0.001), new(0.998, 0.499, 0.001), new(0.998, 0.749, 0.001),
            new(0.998, 0.899, 0.001)
        };

        private readonly double[] _values;
        private readonly int _period;
        private readonly int _window;
        private readonly Parameters _fitted;
        private readonly double _reportedTrend;
        private readonly double[] _errors;
        private readonly double[] _season;
        private readonly double _level;
        private readonly double _trend;

        /// <param name="values">The evenly spaced series, with two values or more.</param>
        /// <param name="period">The length of the season, or zero for none.</param>
        internal FormulaForecastModel(double[] values, int period) {
            _values = values;
            int count = values.Length;
            _period = period;
            _window = TestLength(count, _period);

            double[] extended = Extend(values, _period);
            Start(extended, _period, out double level, out double startTrend, out double[] pattern);
            _fitted = count == 3 ? ShortSeries : Fit(extended, _period, level, startTrend, pattern);

            _season = (double[])pattern.Clone();
            _errors = new double[count];
            _level = level;
            _trend = startTrend;
            int recent = Math.Min(count - 1, Math.Max(6, (count - 1) / 2));
            double sum = 0, squares = 0;
            for (int index = 1; index < count; index++) {
                _errors[index] = Advance(values[index], index, _fitted, ref _level, ref _trend, _season, _period);
                if (index < count - recent) continue;
                sum += _trend;
                squares += _trend * _trend;
            }
            _reportedTrend = _fitted.Trend;
            double mean = sum / recent, spread = recent < 2 ? 0 : Math.Sqrt(Math.Max(0, squares - sum * mean) / (recent - 1));
            // Where the trend varies by more than its own size, Excel continues from the last value with the trend of the whole series.
            if (spread > Math.Abs(mean) * (1 + 1e-9)) {
                _level = values[count - 1] - (_period == 0 ? 0 : _season[(count - 1) % _period]);
                _trend = startTrend;
                _reportedTrend = LeastTrend;
                HasUncertainTrend = count > 6 && count < 14 && spread < 1.5 * Math.Abs(mean);
            }
        }

        /// <summary>Whether a short series is too close to where Excel continues it in another way, so the forecast is not certain.</summary>
        internal bool HasUncertainTrend { get; }

        /// <summary>
        /// The season Excel calculates with when one is given, or null for a length where that is not known. A season longer than the
        /// series has cycles for is left out.
        /// </summary>
        internal static int? UsableSeason(int count, double season) =>
            season < 2 || season >= 0.7 * count ? 0
            : ExtendedLength(season) < 2d * count || count >= 10 && season <= 0.6 * count ? (int)season
            : count < 9 ? 0 : null;

        /// <summary>The value a number of steps after the last one, with a straight line between two steps. Negative steps go back.</summary>
        internal double Forecast(double steps) {
            if (!IsFinite(steps) || steps < 1 - _values.Length - 1e-9) return double.NaN;
            double whole = WholeSteps(steps);
            double value = At(whole);
            return whole == steps ? value : value + (steps - whole) * (At(whole + 1) - value);
        }

        /// <summary>The distance from the forecast to each end of its confidence interval.</summary>
        internal double ConfidenceInterval(double steps, double level) {
            if (!IsFinite(steps) || steps <= -1 + 1e-9 || Math.Abs(steps) < 1e-9) return double.NaN;
            double whole = Math.Floor(steps + 1e-9), part = Math.Abs(steps - whole) < 1e-9 ? 0 : steps - whole;
            double variance = Variance(whole);
            if (part > 0) variance += part * (Variance(whole + 1) - variance);
            return level == 0 ? 0 : ExcelFormulaDistributions.NormalInverse(0.5 + level / 2) * Math.Sqrt(variance);
        }

        /// <summary>One of the first seven statistics of FORECAST.ETS.STAT.</summary>
        internal double Statistic(int number) {
            switch (number) {
                case 1: return _fitted.Level;
                case 2: return _reportedTrend;
                case 3: return _period == 0 ? NoSeason : _fitted.Season;
            }
            int first = _values.Length - _window;
            double absolute = 0, squares = 0, share = 0;
            for (int index = first; index < _values.Length; index++) {
                double error = Math.Abs(_errors[index]);
                absolute += error;
                squares += error * error;
                if (error > 0) share += 2 * error / (Math.Abs(_values[index]) + Math.Abs(_values[index] - _errors[index]));
            }
            switch (number) {
                case 4:
                    int compared = first == 0 ? _values.Length : first;
                    double changes = 0;
                    for (int index = 1; index < compared; index++) changes += Math.Abs(_values[index] - _values[index - 1]);
                    return changes == 0 ? 0 : absolute / _window / (changes / (compared - 1));
                case 5: return share / _window;
                case 6: return absolute / _window;
                default: return Math.Sqrt(squares / _window);
            }
        }

        /// <summary>
        /// Finds the length of the season of a series, or zero when it has none. How Excel decides is known only for a season that
        /// clearly repeats and for a series ruled by its trend, so the result is null for the ones between.
        /// </summary>
        internal static int? FindSeason(double[] values) {
            int count = values.Length;
            if (count < 7) return 0;
            double slope = Slope(values, 0, 1), mean = values.Average(), middle = (count - 1) / 2d, scale = values.Max(static value => Math.Abs(value));
            double[] rest = new double[count];
            double total = 0;
            for (int index = 0; index < count; index++) {
                rest[index] = values[index] - mean - slope * (index - middle);
                total += rest[index] * rest[index];
            }
            if (Math.Sqrt(total / count) <= 1e-9 * scale) return 0;

            double[] power = FormulaFourierTransform.Power(rest);
            double all = power.Sum();
            int cycles = Array.IndexOf(power, power.Max());
            if (cycles < 3) return power[1] + power[2] > 0.65 * all ? 0 : null;
            int season = (int)Math.Round(count / (double)cycles);
            double Repeats(int lag) {
                double sum = 0;
                for (int index = lag; index < count; index++) sum += rest[index] * rest[index - lag];
                return sum / total;
            }
            double repeats = Repeats(season);
            if (repeats <= Repeats(season + 1) || season > 2 && repeats <= Repeats(season - 1)) return null;
            if (repeats >= 0.6) return season;
            // The strongest wave next to its multiples and the ones beside it.
            double other = 0;
            for (int index = 1; index < power.Length; index++)
                if (index % cycles != 0 && Math.Abs(index - cycles) > 1) other = Math.Max(other, power[index]);
            return repeats >= 0.3 && cycles >= 4 && power[cycles] >= 4 * other ? season : null;
        }

        private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

        /// <summary>The step before a target. Between two past points Excel continues the line of the next two steps, not the one around it.</summary>
        private static double WholeSteps(double steps) {
            double nearest = Math.Round(steps);
            return Math.Abs(steps - nearest) < 1e-9 ? nearest : Math.Truncate(steps);
        }

        private double At(double steps) => _level + steps * _trend + (_period == 0 ? 0 : _season[SeasonIndex(steps)]);

        private int SeasonIndex(double steps) {
            double index = (_values.Length - 1 + steps) % _period;
            return (int)(index < 0 ? index + _period : index);
        }

        /// <summary>The variance of a forecast error, which grows with each step by what the smoothing carries over.</summary>
        private double Variance(double steps) {
            if (steps < 1) return 0;
            double squares = 0;
            foreach (double error in _errors) squares += error * error;
            double a = _fitted.Level, b = _reportedTrend, count = steps - 1;
            double sum = 1 + count * a * a + a * b * count * steps + b * b * count * steps * (2 * count + 1) / 6;
            if (_period != 0) {
                // Each whole season adds its parameter once: (a + b j + g)² - (a + b j)² for j = m, 2m, 3m ...
                double g = _fitted.Season, cycles = Math.Floor(count / _period);
                sum += cycles * g * (g + 2 * a) + g * b * _period * cycles * (cycles + 1);
            }
            return squares / _values.Length * sum;
        }

        private static double Advance(double value, int index, Parameters parameters, ref double level, ref double trend, double[] season, int period) {
            int phase = period == 0 ? 0 : index % period;
            double error = value - (level + trend + (period == 0 ? 0 : season[phase]));
            level += trend + parameters.Level * error;
            trend += parameters.Trend * error;
            if (period != 0) season[phase] += parameters.Season * error;
            return error;
        }

        /// <summary>
        /// Picks the parameters with the least squared error, one step ahead over the first part of the series
        /// and from there on for every step of the last part.
        /// </summary>
        private static Parameters Fit(double[] values, int period, double startLevel, double startTrend, double[] pattern) {
            int split = values.Length - (values.Length > 10 ? TestLength(values.Length, period) : 0);
            double spread = values.Max() - values.Min(), exact = spread * spread * 1e-24, best = double.PositiveInfinity;
            var season = new double[pattern.Length];
            Parameters result = default;
            foreach (Parameters parameters in period == 0 ? Trends : Seasons) {
                double level = startLevel, trend = startTrend, loss = 0;
                pattern.CopyTo(season, 0);
                for (int index = 1; index < split; index++) {
                    double error = Advance(values[index], index, parameters, ref level, ref trend, season, period);
                    loss += error * error;
                }
                for (int index = split; index < values.Length; index++) {
                    double error = values[index] - level - trend * (index - split + 1) - (period == 0 ? 0 : season[index % period]);
                    loss += error * error;
                }
                if (loss < best && best > exact) { best = loss; result = parameters; }
            }
            return result;
        }

        /// <summary>How many of the last values are kept apart to compare the forecasts with. Ten values or fewer are not split.</summary>
        private static int TestLength(int count, int period) => count <= 10 ? count
            : Math.Max(1, Math.Min(Math.Max(Math.Max(10, 2 * period), (int)Math.Ceiling(0.2 * count - 1e-9)), (int)(0.4 * count + 1e-9)));

        private static double ExtendedLength(double period) => 4 * Math.Max(period, 2) - Math.Floor(Math.Max(period, 2) / 2);

        /// <summary>Repeats the start of a short series along its trend, so that every point of the season has enough values.</summary>
        private static double[] Extend(double[] values, int period) {
            int length = (int)ExtendedLength(period), cycle = Math.Max(period, 2);
            if (values.Length >= length || period == 0 && length >= 2 * values.Length) return values;
            double slope = 0;
            for (int phase = 0; phase < period; phase++) slope += Slope(values, phase, period) / period / period;
            if (period == 0) slope = Slope(values, 0, 1);
            var result = new double[length];
            values.CopyTo(result, 0);
            for (int index = values.Length; index < length; index++) result[index] = values[index % cycle] + (index - index % cycle) * slope;
            return result;
        }

        /// <summary>The level, trend and season the smoothing starts with.</summary>
        private static void Start(double[] values, int period, out double level, out double trend, out double[] season) {
            season = Array.Empty<double>();
            double[] plain = values;
            if (period != 0) {
                season = AverageSeason(values, period);
                plain = new double[values.Length];
                for (int index = 0; index < values.Length; index++) plain[index] = values[index] - season[index % period];
            }
            level = plain[0];
            trend = Slope(plain, 0, 1);
        }

        private static double[] AverageSeason(double[] values, int period) {
            var season = new double[period];
            var counts = new int[period];
            int first = period / 2 - 1, span = 2 * period;
            double sum = 0;
            for (int index = 0; index < span - 1; index++) sum += values[index];
            for (int index = first; index < first + 3 * period && index - first + span < values.Length; index++) {
                sum += values[index - first + span - 1];
                season[index % period] += values[index] - sum / span;
                counts[index % period]++;
                sum -= values[index - first];
            }
            for (int phase = 0; phase < period; phase++) season[phase] /= counts[phase];
            double mean = season.Average();
            for (int phase = 0; phase < period; phase++) season[phase] -= mean;
            return season;
        }

        /// <summary>The slope of the line through every <paramref name="step"/>th value, for one position. Zero for a single value.</summary>
        private static double Slope(double[] values, int first, int step) {
            int count = (values.Length - first + step - 1) / step;
            if (count < 2) return 0;
            double middle = (count - 1) / 2d, products = 0, squares = 0;
            for (int index = 0; index < count; index++) {
                products += (index - middle) * values[first + index * step];
                squares += (index - middle) * (index - middle);
            }
            return products / squares;
        }

        private readonly struct Parameters {
            internal Parameters(double level, double trend, double season) { Level = level; Trend = trend; Season = season; }
            internal double Level { get; }
            internal double Trend { get; }
            internal double Season { get; }
        }
    }
}
