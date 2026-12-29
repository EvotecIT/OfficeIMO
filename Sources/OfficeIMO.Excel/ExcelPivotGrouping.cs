
namespace OfficeIMO.Excel {
    /// <summary>
    /// Describes date or numeric grouping metadata for a pivot source field.
    /// </summary>
    public sealed class ExcelPivotGrouping {
        private ExcelPivotGrouping(
            string fieldName,
            ExcelPivotGroupBy groupBy,
            DateTime? startDate,
            DateTime? endDate,
            double? startNumber,
            double? endNumber,
            double? interval,
            bool autoStart,
            bool autoEnd,
            IReadOnlyList<ExcelPivotGroupBy>? generatedDateLevels = null) {
            FieldName = string.IsNullOrWhiteSpace(fieldName) ? throw new ArgumentNullException(nameof(fieldName)) : fieldName.Trim();
            GroupBy = groupBy;
            StartDate = startDate;
            EndDate = endDate;
            StartNumber = startNumber;
            EndNumber = endNumber;
            Interval = interval;
            AutoStart = autoStart;
            AutoEnd = autoEnd;
            GeneratedDateLevels = generatedDateLevels ?? Array.Empty<ExcelPivotGroupBy>();
        }

        /// <summary>Creates date grouping metadata for a pivot field.</summary>
        public static ExcelPivotGrouping Date(string fieldName, ExcelPivotGroupBy groupBy, DateTime? startDate = null, DateTime? endDate = null, double? interval = null) {
            if (!IsDateGroupBy(groupBy)) {
                throw new ArgumentException("Date grouping must use days, months, quarters, years, hours, minutes, or seconds.", nameof(groupBy));
            }
            if (interval.HasValue && interval.Value <= 0) {
                throw new ArgumentOutOfRangeException(nameof(interval), "Grouping interval must be greater than zero.");
            }

            return new ExcelPivotGrouping(fieldName, groupBy, startDate, endDate, null, null, interval, startDate == null, endDate == null);
        }

        /// <summary>Creates generated date hierarchy fields for a pivot field, such as years, quarters, and months. Longer periods come first, whatever the order of the levels.</summary>
        public static ExcelPivotGrouping DateHierarchy(string fieldName, params ExcelPivotGroupBy[] levels) {
            return DateHierarchy(fieldName, levels, null, null);
        }

        /// <summary>Creates generated date hierarchy fields for a pivot field, such as years, quarters, and months. Longer periods come first, whatever the order of the levels.</summary>
        public static ExcelPivotGrouping DateHierarchy(string fieldName, IEnumerable<ExcelPivotGroupBy> levels, DateTime? startDate = null, DateTime? endDate = null) {
            var normalizedLevels = NormalizeDateHierarchyLevels(levels);
            return new ExcelPivotGrouping(
                fieldName,
                normalizedLevels[0],
                startDate,
                endDate,
                null,
                null,
                null,
                startDate == null,
                endDate == null,
                normalizedLevels);
        }

        /// <summary>Creates numeric range grouping metadata for a pivot field.</summary>
        public static ExcelPivotGrouping Number(string fieldName, double interval, double? startNumber = null, double? endNumber = null) {
            if (double.IsNaN(interval) || double.IsInfinity(interval) || interval <= 0) {
                throw new ArgumentOutOfRangeException(nameof(interval), "Grouping interval must be finite and greater than zero.");
            }
            if (startNumber.HasValue && (double.IsNaN(startNumber.Value) || double.IsInfinity(startNumber.Value)))
                throw new ArgumentOutOfRangeException(nameof(startNumber), "Grouping start must be finite.");
            if (endNumber.HasValue && (double.IsNaN(endNumber.Value) || double.IsInfinity(endNumber.Value)))
                throw new ArgumentOutOfRangeException(nameof(endNumber), "Grouping end must be finite.");
            if (startNumber.HasValue && endNumber.HasValue && endNumber.Value <= startNumber.Value)
                throw new ArgumentOutOfRangeException(nameof(endNumber), "Grouping end must be greater than start.");

            return new ExcelPivotGrouping(fieldName, ExcelPivotGroupBy.Range, null, null, startNumber, endNumber, interval, startNumber == null, endNumber == null);
        }

        /// <summary>Returns this grouping with bounds that follow the source data when Excel refreshes the pivot table.</summary>
        internal ExcelPivotGrouping WithAutomaticBounds(bool start, bool end) =>
            new ExcelPivotGrouping(FieldName, GroupBy, StartDate, EndDate, StartNumber, EndNumber, Interval, start, end);

        /// <summary>Gets the source field name.</summary>
        public string FieldName { get; }

        /// <summary>Gets the OpenXML grouping mode.</summary>
        public ExcelPivotGroupBy GroupBy { get; }

        /// <summary>Gets the optional date grouping start.</summary>
        public DateTime? StartDate { get; }

        /// <summary>Gets the optional date grouping end.</summary>
        public DateTime? EndDate { get; }

        /// <summary>Gets the optional numeric grouping start.</summary>
        public double? StartNumber { get; }

        /// <summary>Gets the optional numeric grouping end.</summary>
        public double? EndNumber { get; }

        /// <summary>Gets the grouping interval.</summary>
        public double? Interval { get; }

        /// <summary>Gets whether Excel should infer the start of the grouping range.</summary>
        public bool AutoStart { get; }

        /// <summary>Gets whether Excel should infer the end of the grouping range.</summary>
        public bool AutoEnd { get; }

        /// <summary>Gets generated date hierarchy levels requested for this source field.</summary>
        public IReadOnlyList<ExcelPivotGroupBy> GeneratedDateLevels { get; }

        internal bool IsDateGrouping => IsDateGroupBy(GroupBy);

        internal bool HasGeneratedDateLevels => GeneratedDateLevels.Count > 0;

        private static IReadOnlyList<ExcelPivotGroupBy> NormalizeDateHierarchyLevels(IEnumerable<ExcelPivotGroupBy> levels) {
            ArgumentNullException.ThrowIfNull(levels);

            var list = new List<ExcelPivotGroupBy>();
            var used = new HashSet<ExcelPivotGroupBy>();
            foreach (var level in levels) {
                if (!IsDateGroupBy(level)) {
                    throw new ArgumentException("Date hierarchy levels must use days, months, quarters, years, hours, minutes, or seconds.", nameof(levels));
                }

                if (!used.Add(level)) {
                    throw new ArgumentException($"Date hierarchy level '{level}' was specified more than once.", nameof(levels));
                }

                list.Add(level);
            }

            if (list.Count == 0) {
                throw new ArgumentException("At least one date hierarchy level must be specified.", nameof(levels));
            }

            // Excel nests date groups from the longest period down and numbers the enum the other way round.
            return list.OrderByDescending(level => level).ToArray();
        }

        private static bool IsDateGroupBy(ExcelPivotGroupBy groupBy) {
            return groupBy == ExcelPivotGroupBy.Seconds
                || groupBy == ExcelPivotGroupBy.Minutes
                || groupBy == ExcelPivotGroupBy.Hours
                || groupBy == ExcelPivotGroupBy.Days
                || groupBy == ExcelPivotGroupBy.Months
                || groupBy == ExcelPivotGroupBy.Quarters
                || groupBy == ExcelPivotGroupBy.Years;
        }
    }
}
