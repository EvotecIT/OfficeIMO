namespace OfficeIMO.Excel {
    /// <summary>
    /// The evenly spaced series the FORECAST.ETS functions calculate with: sorted, with one value for each point in time
    /// and with missing points filled in.
    /// </summary>
    internal sealed class FormulaForecastSeries {
        private const double MaximumMissingShare = 0.3;
        private const double LastDate = 2958466;
        private readonly double _last;
        private readonly double _step;
        private readonly int _months;
        private readonly int _dateOffset;

        private FormulaForecastSeries(double[] values, double last, double step, double? stepSize, int months, int dateOffset) {
            Values = values;
            _last = last;
            _step = step;
            StepSize = stepSize;
            _months = months;
            _dateOffset = dateOffset;
        }

        internal double[] Values { get; }

        /// <summary>The distance between two points, or null where the months of the timeline leave it open.</summary>
        internal double? StepSize { get; }

        /// <summary>How many steps a point in time is after the last value of the series.</summary>
        internal double StepsAfterLast(double time) {
            if (_months == 0) return (time - _last) / _step;
            double serial = time + _dateOffset;
            if (!(serial > 60 && serial < LastDate)) return double.NaN;
            DateTime last = DateTime.FromOADate(_last + _dateOffset), date = DateTime.FromOADate(Math.Floor(serial));
            var month = new DateTime(last.Year, last.Month, 1);
            int steps = (int)Math.Floor(MonthsBetween(last, date) / (double)_months) + 1;
            // The day counts from the first of the month, so the 31st of a shorter month lies in the one after it.
            double PointAfter(int count) {
                int months = month.Year * 12 + month.Month - 1 + count * _months;
                if (months < 1900 * 12) return double.NegativeInfinity;
                return months >= 10000 * 12 ? LastDate : new DateTime(months / 12, months % 12 + 1, 1).ToOADate() + last.Day - 1;
            }
            while (PointAfter(steps) > serial) steps--;
            double point = PointAfter(steps);
            return steps + (serial - point) / (PointAfter(steps + 1) - point);
        }

        /// <summary>
        /// Builds the series, or gives the error Excel shows for one without a constant step. It gives neither for a timeline whose
        /// step Excel may take differently.
        /// </summary>
        /// <param name="times">The timeline, in any order.</param>
        /// <param name="values">The value for each point of the timeline.</param>
        /// <param name="interpolates">Whether a missing point lies on the line between its neighbours. Otherwise it is zero.</param>
        /// <param name="aggregation">How values for the same point are joined, 1 to 7 as in Excel.</param>
        /// <param name="dateOffset">The days between a date in the 1900 system and the same date in the workbook.</param>
        /// <param name="error">The error, when there is no series.</param>
        internal static FormulaForecastSeries? Create(IReadOnlyList<double> times, IReadOnlyList<double> values, bool interpolates,
            int aggregation, int dateOffset, out string? error) {
            error = null;
            double[] order = times.ToArray(), sorted = values.ToArray();
            Array.Sort(order, sorted);
            double[] points = order.Distinct().ToArray();
            if (points.Length < 2) { error = "#DIV/0!"; return null; }

            double? stepSize = CommonDistance(Enumerable.Range(1, points.Length - 1).Select(index => points[index] - points[index - 1]), out bool isUneven);
            int[]? monthNumbers = CalendarMonths(points, dateOffset, out int months);
            // Whether Excel counts more than two years in days or in months is not known.
            if (months > 24) return null;
            if (monthNumbers == null && stepSize == null) {
                if (isUneven) error = "#NUM!";
                return null;
            }

            double step = stepSize ?? 0, phase = monthNumbers == null ? CommonPhase(points, step) : 0;
            double SlotOf(int index) => monthNumbers == null
                ? Math.Floor((points[index] - points[0]) / step - phase + 0.5 + 1e-9)
                : Math.Round((monthNumbers[index] - monthNumbers[0]) / (double)months);
            double first = SlotOf(0), length = SlotOf(points.Length - 1) - first + 1;
            // The share of missing points also bounds the length by the number of values given.
            if (double.IsInfinity(length) || length - points.Length > MaximumMissingShare * length) { error = "#NUM!"; return null; }

            var filled = new double[(int)length];
            int previous = -1;
            for (int point = 0, from = 0; point < points.Length;) {
                double slot = SlotOf(point);
                while (point < points.Length && SlotOf(point) == slot) point++;
                int next = from;
                while (next < order.Length && (point == points.Length || order[next] < points[point])) next++;
                int at = (int)(slot - first);
                filled[at] = Aggregate(sorted, from, next - from, aggregation);
                if (interpolates && previous >= 0) {
                    for (int gap = previous + 1; gap < at; gap++)
                        filled[gap] = filled[previous] + (filled[at] - filled[previous]) * (gap - previous) / (at - previous);
                }
                previous = at;
                from = next;
            }
            return new FormulaForecastSeries(filled, points[points.Length - 1], step, stepSize, months, dateOffset);
        }

        private static double Aggregate(double[] values, int first, int count, int method) {
            var part = new ArraySegment<double>(values, first, count);
            switch (method) {
                case 2: case 3: return count;
                case 4: return part.Max();
                case 5:
                    double[] ordered = part.OrderBy(static value => value).ToArray();
                    return (ordered[(count - 1) / 2] + ordered[count / 2]) / 2;
                case 6: return part.Min();
                case 7: return part.Sum();
                default: return part.Average();
            }
        }

        /// <summary>
        /// The distance between more than half of the neighbouring points. Without one the timeline is uneven, unless its distances
        /// are nearly the same, as between dates in months of different lengths.
        /// </summary>
        private static double? CommonDistance(IEnumerable<double> distances, out bool isUneven) {
            double[] all = distances.ToArray();
            IGrouping<double, double> common = all.GroupBy(static distance => Math.Round(distance, 9))
                .OrderByDescending(static group => group.Count()).First();
            isUneven = false;
            if (common.Key > 0 && 2 * common.Count() > all.Length) return common.First();
            double smallest = all.Min();
            isUneven = all.Any(distance => Math.Abs(distance / smallest - Math.Round(distance / smallest)) > 0.15) || all.Count(distance => distance < 1.15 * smallest) * 2 <= all.Length;
            return null;
        }

        /// <summary>Points between two steps belong to the grid that most points lie on.</summary>
        private static double CommonPhase(double[] points, double step) => points
            .Select(point => { double part = (point - points[0]) / step; return Math.Round(part - Math.Floor(part), 6) % 1; })
            .GroupBy(static phase => phase).OrderByDescending(static group => group.Count()).ThenBy(static group => group.Key).First().Key;

        /// <summary>
        /// The month of each point when they are the same day of every month, quarter, half-year or number of years, where a shorter month
        /// has its last day instead. Excel counts other steps in days.
        /// </summary>
        private static int[]? CalendarMonths(double[] points, int dateOffset, out int months) {
            months = 0;
            var dates = new DateTime[points.Length];
            for (int index = 0; index < points.Length; index++) {
                double serial = points[index] + dateOffset;
                // Serials up to 60 name days that differ from the calendar.
                if (!(serial > 60 && serial < LastDate) || serial != Math.Floor(serial)) return null;
                dates[index] = DateTime.FromOADate(serial);
            }
            int day = dates.Max(static date => date.Day);
            if (dates.Any(date => date.Day != Math.Min(day, DateTime.DaysInMonth(date.Year, date.Month)))) return null;
            int[] numbers = Array.ConvertAll(dates, static date => date.Year * 12 + date.Month);
            double? common = CommonDistance(Enumerable.Range(1, numbers.Length - 1).Select(index => (double)(numbers[index] - numbers[index - 1])), out _);
            if (common is not double shared || !(shared is 1 or 3 or 6 || shared % 12 == 0)) return null;
            months = (int)shared;
            return numbers;
        }

        private static int MonthsBetween(DateTime first, DateTime second) => (second.Year - first.Year) * 12 + second.Month - first.Month;
    }
}
