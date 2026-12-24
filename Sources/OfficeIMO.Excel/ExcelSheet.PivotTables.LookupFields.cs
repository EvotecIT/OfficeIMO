using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>The saved items of a pivot field and how a lookup criterion names one of them.</summary>
        private sealed class PivotLookupField {
            internal PivotXml.Element[] Items = Array.Empty<PivotXml.Element>();
            internal PivotNumericGrouping? NumericGroups;
            internal string? GroupBy;

            /// <summary>
            /// Turns a number into the group it stands for: a year, the position of a month or quarter, or the first number
            /// of a range.
            /// </summary>
            internal object? ResolveCriterion(object? expected, out uint? groupIndex) {
                groupIndex = null;
                if (GroupBy == null || expected is not IConvertible || expected is string or bool or DateTime) return expected;
                double number;
                try { number = OfficeIMO.Core.Internal.OfficeRoundTripText.ToDouble(expected, CultureInfo.InvariantCulture); }
                catch (Exception exception) when (exception is FormatException || exception is InvalidCastException || exception is OverflowException) { return expected; }
                switch (GroupBy) {
                    case PivotXml.GroupByValues.Years:
                        return number >= 1 && number <= 9999 && number == Math.Truncate(number) ? number.ToString(CultureInfo.InvariantCulture) : expected;
                    case PivotXml.GroupByValues.Months:
                    case PivotXml.GroupByValues.Quarters:
                        // Items before and after the grouped dates surround the months or quarters.
                        int count = GroupBy == PivotXml.GroupByValues.Months ? 12 : 4;
                        if (Items.Length != count + 2) throw new NotSupportedException("The date pivot group does not list every month or quarter.");
                        groupIndex = number >= 1 && number <= count && number == Math.Truncate(number) ? (uint)number : uint.MaxValue;
                        return expected;
                    case PivotXml.GroupByValues.Range:
                        if (NumericGroups == null) throw new NotSupportedException("The numeric pivot group labels do not match its range boundaries.");
                        return NumericGroups.TryResolveBoundary(expected, out string? label) ? label : expected;
                    default:
                        throw new NotSupportedException("This date pivot group is found by its label only.");
                }
            }

            internal bool Matches(uint index, string caption, object? expected, uint? groupIndex, ExcelDateSystem dateSystem) {
                if (groupIndex.HasValue) return index == groupIndex.Value;
                PivotXml.Element item = Items[(int)index];
                bool equal = item is PivotXml.MissingItem
                    ? expected == null || expected is string label && string.Equals(label, "(blank)", StringComparison.OrdinalIgnoreCase)
                    : PivotLookupValuesEqual(ReadPivotLookupSharedItem(item, dateSystem),
                        item is PivotXml.DateTimeItem && expected is DateTime date ? ExcelDateSystemConverter.ToSerial(date, dateSystem) : expected);
                return equal || caption.Length > 0 && PivotLookupValuesEqual(caption, expected);
            }

            /// <summary>Whether text may name one of the field's dates, which Excel reads in its own language.</summary>
            internal bool IsDateText(object? expected) => expected is string text && text.Any(char.IsDigit)
                && Items.Any(item => item is PivotXml.DateTimeItem);
        }

        private static PivotLookupField ReadPivotLookupField(PivotXml.CacheField[] fields, int index) {
            PivotXml.FieldGroup? group = fields[index].FieldGroup;
            PivotXml.RangeProperties? range = group?.GetFirstChild<PivotXml.RangeProperties>();
            PivotXml.Element[] groups = group?.GetFirstChild<PivotXml.GroupItems>()?.ChildElements.ToArray() ?? Array.Empty<PivotXml.Element>();
            if (groups.Length == 0) {
                // A field that only supplies the dates or items of a group keeps its own values.
                if (range != null || group?.GetFirstChild<PivotXml.DiscreteProperties>() != null)
                    throw new NotSupportedException("The pivot group has no saved items.");
                return new PivotLookupField { Items = fields[index].SharedItems?.ChildElements.ToArray() ?? Array.Empty<PivotXml.Element>() };
            }
            var lookup = new PivotLookupField { Items = groups };
            if (range == null) return lookup;
            lookup.GroupBy = range.GroupBy ?? PivotXml.GroupByValues.Range;
            if (lookup.GroupBy == PivotXml.GroupByValues.Range) {
                try { lookup.NumericGroups = ReadPivotNumericGrouping(fields[index], index); }
                catch (NotSupportedException) { /* The labels still name the groups. */ }
            }
            return lookup;
        }

        /// <summary>
        /// Finds a field of the view by the caption shown there or its source name. A data model names the hierarchy,
        /// as in [Sales].[Region], and the file its level, as in [Sales].[Region].[Region].
        /// </summary>
        private static int FindPivotLookupField(string name, PivotLookupField?[] lookupFields, PivotXml.CacheField[] fields,
            PivotXml.PivotField[] pivotFields, bool external) {
            int source = -1, hierarchy = -1;
            for (int index = 0; index < lookupFields.Length; index++) {
                if (lookupFields[index] == null) continue;
                if (string.Equals(PivotLookupAttribute(pivotFields[index], "name"), name, StringComparison.OrdinalIgnoreCase)) return index;
                string sourceName = fields[index].Name ?? string.Empty;
                if (string.Equals(sourceName, name, StringComparison.OrdinalIgnoreCase)) {
                    if (source < 0) source = index;
                } else if (external && sourceName.StartsWith(name + ".[", StringComparison.OrdinalIgnoreCase)
                    && sourceName.IndexOf("].[", name.Length + 2, StringComparison.Ordinal) < 0) {
                    hierarchy = hierarchy == -1 ? index : -2;
                }
            }
            return source >= 0 ? source : hierarchy;
        }
    }
}
