using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private sealed class PivotNumericGrouping {
            internal double Start, End, Interval;
            internal decimal DecimalStart, DecimalInterval;
            internal bool IntegerRange;
            internal PivotXml.Element[] SavedItems = Array.Empty<PivotXml.Element>();
            internal PivotFieldValues Labels = null!;
            internal ExcelPivotGrouping SourceGrouping = null!;

            internal PivotFieldValue Group(PivotFieldValue raw) {
                if (raw.Kind != PivotFieldValueKind.Number || raw.Number == null)
                    throw new NotSupportedException("Numeric pivot grouping requires numeric source keys.");
                double value = raw.Number.Value;
                if (double.IsNaN(value) || double.IsInfinity(value))
                    throw new NotSupportedException("Numeric pivot grouping requires finite source keys.");
                return Labels.Items[GetNumericGroupIndex(Start, End, Interval, Labels.Items.Count, value)];
            }

            internal bool TryResolveBoundary(object? criterion, out string? label) {
                label = null;
                if (criterion is not IConvertible || criterion is string || criterion is bool || criterion is DateTime)
                    return false;
                double number;
                try { number = OfficeIMO.Core.Internal.OfficeRoundTripText.ToDouble(criterion, CultureInfo.InvariantCulture); }
                catch (Exception exception) when (exception is FormatException || exception is InvalidCastException || exception is OverflowException) {
                    return false;
                }
                if (!IsSupportedGroupNumber(number) || number < Start || number >= End) return false;
                int index;
                if (IntegerRange) {
                    double offset = (number - Start) / Interval;
                    if (offset != Math.Truncate(offset) || offset < 0 || offset >= Labels.Items.Count - 2)
                        return false;
                    index = (int)offset;
                } else {
                    decimal offset = (OfficeDecimalConversion.FromDouble(number) - DecimalStart) / DecimalInterval;
                    if (offset != decimal.Truncate(offset) || offset < 0 || offset >= Labels.Items.Count - 2)
                        return false;
                    index = (int)offset;
                }
                label = Labels.Items[index + 1].Text;
                return true;
            }
        }

        private static PivotNumericGrouping? ReadPivotNumericGrouping(PivotXml.CacheField field, int index) {
            PivotXml.FieldGroup? group = field.FieldGroup;
            if (group == null) return null;
            PivotXml.RangeProperties? range = group.GetFirstChild<PivotXml.RangeProperties>();
            if (group.Base != index || group.ParentId != null || range == null
                || range.GroupBy is string groupBy && groupBy != PivotXml.GroupByValues.Range
                || range.StartNumber == null || range.EndNum == null || range.GroupInterval == null)
                throw new NotSupportedException("This grouped pivot profile is not qualified for numeric materialization or lookup.");
            double start = range.StartNumber.Value, end = range.EndNum.Value, interval = range.GroupInterval.Value;
            if (!TryGetNumericGroupSpan(start, end, interval, out int span))
                throw new NotSupportedException("The numeric pivot grouping bounds are invalid.");
            PivotXml.Element[] items = group.GetFirstChild<PivotXml.GroupItems>()?.ChildElements.ToArray()
                ?? Array.Empty<PivotXml.Element>();
            if (items.Length != span + 2 || items.Any(item => item is not PivotXml.StringItem))
                throw new NotSupportedException("The numeric pivot group labels do not match its range boundaries.");
            var labels = items.Cast<PivotXml.StringItem>().Select(item => PivotFieldValue.FromText(item.Val ?? string.Empty)).ToList();
            if (labels.Distinct().Count() != labels.Count)
                throw new NotSupportedException("The numeric pivot group labels are not distinct.");
            bool integerRange = IsIntegerNumericGroup(start, end, interval);
            return new PivotNumericGrouping {
                Start = start, End = end, Interval = interval,
                IntegerRange = integerRange,
                DecimalStart = integerRange ? 0 : OfficeDecimalConversion.FromDouble(start),
                DecimalInterval = integerRange ? 0 : OfficeDecimalConversion.FromDouble(interval),
                SavedItems = items, Labels = new PivotFieldValues(labels),
                SourceGrouping = ExcelPivotGrouping.Number(field.Name ?? string.Empty, interval, start, end)
            };
        }

        private static PivotFieldValues? BuildAuthorNumericGroupLabels(ExcelPivotGrouping grouping) {
            if (grouping.GroupBy != ExcelPivotGroupBy.Range || grouping.StartNumber is not double start
                || grouping.EndNumber is not double end || grouping.Interval is not double interval
                || !TryGetNumericGroupSpan(start, end, interval, out int span))
                return null;
            bool integerRange = IsIntegerNumericGroup(start, end, interval);
            decimal decimalStart = integerRange ? 0 : OfficeDecimalConversion.FromDouble(start);
            decimal decimalEnd = integerRange ? 0 : OfficeDecimalConversion.FromDouble(end);
            decimal decimalInterval = integerRange ? 0 : OfficeDecimalConversion.FromDouble(interval);
            var labels = new List<PivotFieldValue>(span + 2) {
                PivotFieldValue.FromText("<" + (integerRange ? FormatIntegerGroupNumber(start)
                    : OfficeIMO.Core.Internal.OfficeRoundTripText.Format(start, CultureInfo.InvariantCulture)))
            };
            for (int index = 0; index < span; index++) {
                if (integerRange) {
                    double lower = start + index * interval;
                    double upper = index == span - 1 ? end : lower + interval - 1;
                    labels.Add(PivotFieldValue.FromText(FormatIntegerGroupNumber(lower)
                        + "-" + FormatIntegerGroupNumber(upper)));
                } else {
                    decimal lower = decimalStart + index * decimalInterval;
                    decimal upper = index == span - 1 ? decimalEnd : lower + decimalInterval;
                    labels.Add(PivotFieldValue.FromText(lower.ToString(CultureInfo.InvariantCulture)
                        + "-" + upper.ToString(CultureInfo.InvariantCulture)));
                }
            }
            labels.Add(PivotFieldValue.FromText(">" + (integerRange ? FormatIntegerGroupNumber(end)
                : OfficeIMO.Core.Internal.OfficeRoundTripText.Format(end, CultureInfo.InvariantCulture))));
            return new PivotFieldValues(labels);
        }

        /// <summary>The group names that an authored grouping with complete bounds gets, in their stored order.</summary>
        internal static IReadOnlyList<string>? GetPivotGroupLabels(ExcelPivotGrouping grouping) =>
            grouping.GroupBy == ExcelPivotGroupBy.Range ? BuildAuthorNumericGroupLabels(grouping)?.TextValues
                : grouping.StartDate is DateTime start && grouping.EndDate is DateTime end && end >= start
                    && grouping.GroupBy is ExcelPivotGroupBy.Years or ExcelPivotGroupBy.Quarters or ExcelPivotGroupBy.Months
                    ? new NativePivotDateGrouping(grouping.FieldName, grouping.GroupBy, start, end).Labels.TextValues : null;

        private static string FormatIntegerGroupNumber(double number) =>
            ((long)number).ToString(CultureInfo.InvariantCulture);

        private static bool IsSupportedGroupNumber(double number) => !double.IsNaN(number)
            && !double.IsInfinity(number) && Math.Abs(number) <= 9_000_000_000_000_000d;

        internal static bool IsIntegerNumericGroup(double start, double end, double interval) =>
            start == Math.Truncate(start) && end == Math.Truncate(end) && interval == Math.Truncate(interval);

        /// <summary>The position of a number among the labels of a group range: below it, its groups, above it.</summary>
        internal static int GetNumericGroupIndex(double start, double end, double interval, int labelCount, double number) {
            if (number < start) return 0;
            if (number > end) return labelCount - 1;
            int index = IsIntegerNumericGroup(start, end, interval) ? (int)Math.Floor((number - start) / interval)
                : (int)decimal.Floor((OfficeDecimalConversion.FromDouble(number) - OfficeDecimalConversion.FromDouble(start))
                    / OfficeDecimalConversion.FromDouble(interval));
            return Math.Min(index + 1, labelCount - 2);
        }

        internal static bool TryGetNumericGroupSpan(double start, double end, double interval, out int span) {
            span = 0;
            if (!IsSupportedGroupNumber(start) || !IsSupportedGroupNumber(end)
                || !IsSupportedGroupNumber(interval) || interval <= 0 || end <= start)
                return false;
            double approximateSpan = (end - start) / interval;
            if (double.IsInfinity(approximateSpan) || approximateSpan > 100_000) return false;
            if (IsIntegerNumericGroup(start, end, interval)) {
                double integerCount = Math.Ceiling(approximateSpan);
                if (integerCount < 1 || integerCount > 99_998) return false;
                span = (int)integerCount;
                return true;
            }
            decimal decimalInterval = OfficeDecimalConversion.FromDouble(interval);
            if (decimalInterval <= 0) return false;
            decimal count = decimal.Ceiling((OfficeDecimalConversion.FromDouble(end) - OfficeDecimalConversion.FromDouble(start)) / decimalInterval);
            if (count < 1 || count > 99_998) return false;
            span = (int)count;
            return true;
        }

        private static PivotFieldValue MaterializedPivotAxisKey(ExcelSheet source, int row, int column, int field,
            IReadOnlyDictionary<int, PivotNumericGrouping> groupings,
            IReadOnlyDictionary<int, PivotDateGrouping> dateGroupings,
            IReadOnlyDictionary<int, PivotManualGrouping> manualGroupings) {
            if (dateGroupings.TryGetValue(field, out var dateGrouping))
                return dateGrouping.Group(source.GetPivotFieldValue(row, column, null));
            if (manualGroupings.TryGetValue(field, out var manualGrouping))
                return manualGrouping.Group(source.GetPivotFieldValue(row, column, null));
            if (groupings.TryGetValue(field, out var grouping))
                return grouping.Group(source.GetPivotFieldValue(row, column, grouping.SourceGrouping));
            return source.GetPivotFieldValue(row, column, null);
        }
    }
}
