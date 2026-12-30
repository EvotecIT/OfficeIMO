using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private const string PivotAmbiguousItemReason =
        "Pivots that select or hide an item which shares its value or its name with another one, or which the other format cannot name, are not translated.";

    /// <summary>
    /// The distinct values of one pivot source column. ODF names an item by the text of its cell, Excel by its value without regard to case,
    /// so an item can be selected or hidden in both only when one text stands for one value.
    /// </summary>
    private sealed class PivotSourceColumn {
        private sealed class Item {
            internal Item(string text, int kind) { Text = text; Kind = kind; }
            internal string Text { get; }
            internal int Kind { get; }
            internal bool IsShared { get; set; }
        }

        private readonly Dictionary<string, Item> _items = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, List<OdsCellValue>> _valuesByText = new(StringComparer.Ordinal);
        private readonly Dictionary<string, string?> _itemsByText = new(StringComparer.Ordinal);
        private bool _hasUnnamedItems;

        internal bool HasBlanks { get; private set; }
        internal IReadOnlyDictionary<string, List<OdsCellValue>> ValuesByText => _valuesByText;

        internal static PivotSourceColumn Read(IReadOnlyList<OdsRowRun> rows, SpreadsheetRangeReference source, long column) {
            var result = new PivotSourceColumn();
            var seen = new HashSet<(string Text, OdsCellValueKind Kind, string Value)>();
            long firstRow = source.Start.Row!.Value, lastRow = source.End!.Row!.Value - 1, filled = 0;
            foreach (OdsRowRun row in rows) {
                if (row.StartRow > lastRow) break;
                long first = Math.Max(row.StartRow, firstRow), last = Math.Min(lastRow, SaturatingAdd(row.StartRow, row.RepeatCount) - 1);
                if (first > last) continue;
                foreach (OdsCellRun cell in row.CellRuns) {
                    if (cell.StartColumn > column) break;
                    if (column >= SaturatingAdd(cell.StartColumn, cell.RepeatCount) || cell.IsCovered) continue;
                    OdsCellValue value = cell.Value;
                    string text = value.ToString();
                    if (value.Kind == OdsCellValueKind.Empty || text.Length == 0) continue;
                    filled += last - first + 1;
                    if (seen.Add((text, value.Kind, value.LexicalValue))) result.Add(text, value);
                }
            }
            result.HasBlanks = filled < lastRow - firstRow + 1;
            return result;
        }

        /// <summary>The text of every record of the column, in the order of the source range; empty for a blank cell.</summary>
        internal static string[] ReadTexts(IReadOnlyList<OdsRowRun> rows, SpreadsheetRangeReference source, long column) {
            long firstRow = source.Start.Row!.Value, lastRow = source.End!.Row!.Value - 1;
            var texts = new string[lastRow - firstRow + 1];
            for (int index = 0; index < texts.Length; index++) texts[index] = string.Empty;
            foreach (OdsRowRun row in rows) {
                if (row.StartRow > lastRow) break;
                long first = Math.Max(row.StartRow, firstRow), last = Math.Min(lastRow, SaturatingAdd(row.StartRow, row.RepeatCount) - 1);
                if (first > last) continue;
                foreach (OdsCellRun cell in row.CellRuns) {
                    if (cell.StartColumn > column) break;
                    if (column >= SaturatingAdd(cell.StartColumn, cell.RepeatCount) || cell.IsCovered || cell.Value.Kind == OdsCellValueKind.Empty) continue;
                    string text = cell.Value.ToString();
                    for (long index = first; index <= last; index++) texts[index - firstRow] = text;
                }
            }
            return texts;
        }

        /// <summary>
        /// Conditions for the cells that show a text, one for each value behind it.
        /// Returns null when a value cannot be compared.
        /// </summary>
        internal IReadOnlyList<OdsDataPilotCondition>? GetConditions(int column, string text, bool isEqual) {
            if (text.Length == 0) return new[] { new OdsDataPilotCondition(column, null, null, isEqual) };
            if (!_valuesByText.TryGetValue(text, out List<OdsCellValue>? values)) return Array.Empty<OdsDataPilotCondition>();
            var result = new List<OdsDataPilotCondition>();
            foreach (OdsCellValue value in values) {
                if (value.Kind == OdsCellValueKind.String) result.Add(new OdsDataPilotCondition(column, text, null, isEqual));
                else if (TryGetComparedNumber(value, out double number)) result.Add(new OdsDataPilotCondition(column, null, number, isEqual));
                else return null;
            }
            return result;
        }

        internal static bool TryGetComparedNumber(OdsCellValue value, out double number) {
            number = value.Kind == OdsCellValueKind.Boolean && value.AsBoolean() ? 1 : 0;
            if (value.Kind == OdsCellValueKind.Boolean) return true;
            if (!TryGetPivotDate(value, out DateTime date)) return TryGetPivotNumber(value, out number);
            // The converter keeps the default null date of ODF.
            number = (date - new DateTime(1899, 12, 30)).TotalDays;
            return true;
        }

        /// <summary>Whether a text stands for one value of the column, so that ODF can hide it alone.</summary>
        internal bool IsNamedAlone(string text) => text.Length == 0
            || _itemsByText.TryGetValue(text, out string? key) && key != null && !_items[key].IsShared;

        private void Add(string text, OdsCellValue value) {
            if (!_valuesByText.TryGetValue(text, out List<OdsCellValue>? values)) _valuesByText.Add(text, values = new List<OdsCellValue>());
            values.Add(value);
            string? key = GetExcelItem(value);
            if (key == null) {
                _hasUnnamedItems = true;
            } else {
                int kind = value.Kind switch {
                    OdsCellValueKind.String => 0, OdsCellValueKind.Boolean => 1, OdsCellValueKind.Date => 2, _ => 3
                };
                if (!_items.TryGetValue(key, out Item? item)) _items.Add(key, item = new Item(text, kind));
                else if (item.Kind != kind || item.Text != text) item.IsShared = true;
            }
            if (values.Count == 1) {
                _itemsByText.Add(text, key);
            } else if (!string.Equals(_itemsByText[text], key, StringComparison.OrdinalIgnoreCase)) {
                if (_itemsByText[text] is string other) _items[other].IsShared = true;
                if (key != null) _items[key].IsShared = true;
                _itemsByText[text] = null;
            }
        }

        /// <summary>
        /// Finds the text of the cells that an Excel pivot item stands for, or null when no cell has its value any more.
        /// Returns false when the text would not name that item alone.
        /// </summary>
        internal bool TryFindText(string excelItem, out string? text) {
            text = null;
            if (excelItem.Length == 0) {
                if (HasBlanks) text = string.Empty;
                return true;
            }
            if (!_items.TryGetValue(excelItem, out Item? item)) {
                string? key = bool.TryParse(excelItem, out bool boolean) ? boolean ? "1" : "0"
                    : double.TryParse(excelItem, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) ? InvariantNumberText.Get(number)
                    : DateTime.TryParse(excelItem, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out DateTime date) ? FormatDateItem(date)
                    : null;
                if (key == null || !_items.TryGetValue(key, out item)) return !_hasUnnamedItems;
            }
            if (item.IsShared) return false;
            text = item.Text;
            return true;
        }

        /// <summary>
        /// Finds the Excel item of an ODF member, or null when no cell has its text or value any more.
        /// Returns false when Excel would not name that member alone.
        /// </summary>
        internal bool TryFindExcelItem(string member, out string? excelItem) {
            excelItem = null;
            if (FindMember(member) is not string text) {
                if (member.Length == 0 && HasBlanks) excelItem = string.Empty;
                return true;
            }
            if (_itemsByText[text] is not string key || _items[key].IsShared) return false;
            excelItem = key;
            return true;
        }

        /// <summary>The text of the cells that an ODF member names by their text or, for numbers and dates, by their value.</summary>
        internal string? FindMember(string member) => _valuesByText.ContainsKey(member) ? member
            : _items.TryGetValue(member, out Item? item) && item.Kind >= 2 ? item.Text : null;

        /// <summary>The name that a new Excel pivot gives the item of a cell value; null when it cannot be told in advance.</summary>
        internal static string? GetExcelItem(OdsCellValue value) {
            try {
                return value.Kind switch {
                    OdsCellValueKind.Empty => string.Empty,
                    OdsCellValueKind.String => value.LexicalValue,
                    OdsCellValueKind.Number or OdsCellValueKind.Percentage or OdsCellValueKind.Currency => InvariantNumberText.Get(value.AsDouble()),
                    OdsCellValueKind.Boolean => value.AsBoolean() ? "1" : "0",
                    OdsCellValueKind.Date => TryGetPivotDate(value, out DateTime date) ? FormatDateItem(date) : null,
                    _ => null
                };
            } catch (Exception exception) when (exception is FormatException or OverflowException) {
                return null;
            }
        }

        // Excel keeps times to the millisecond.
        private static string FormatDateItem(DateTime date) =>
            new DateTime(Math.Min(date.Ticks + TimeSpan.TicksPerMillisecond / 2, DateTime.MaxValue.Ticks) / TimeSpan.TicksPerMillisecond
                * TimeSpan.TicksPerMillisecond, DateTimeKind.Unspecified).ToString("O", CultureInfo.InvariantCulture);
    }

    private static bool TryGetPivotDate(OdsCellValue value, out DateTime date) {
        date = default;
        if (value.Kind != OdsCellValueKind.Date) return false;
        try {
            DateTimeOffset moment = value.AsDateTimeOffset();
            date = HasExplicitTimeZone(value.LexicalValue) ? moment.UtcDateTime : moment.DateTime;
            return true;
        } catch (FormatException) {
            return false;
        }
    }

    private static bool TryGetPivotNumber(OdsCellValue value, out double number) {
        number = 0;
        if (value.Kind is not (OdsCellValueKind.Number or OdsCellValueKind.Percentage or OdsCellValueKind.Currency)) return false;
        try {
            number = value.AsDouble();
            return Math.Abs(number) <= 9_000_000_000_000_000d;
        } catch (Exception exception) when (exception is FormatException or OverflowException) {
            return false;
        }
    }

    /// <summary>
    /// Number or date groups with their bounds. Excel stores the values below the range first, then the groups, then the values above it.
    /// </summary>
    private sealed class PivotGroupRange {
        private readonly ExcelPivotGroupBy _groupBy;
        private readonly double _start, _end, _interval;
        private readonly DateTime _startDate, _endDate;

        private PivotGroupRange(ExcelPivotGroupBy groupBy, double start, double end, double interval, DateTime startDate, DateTime endDate) {
            _groupBy = groupBy;
            _start = start; _end = end; _interval = interval;
            _startDate = startDate; _endDate = endDate;
        }

        internal double Start => _start;
        internal double End => _end;

        /// <summary>Fills missing bounds from the data as Excel does; null when the column has no value to group.</summary>
        internal static PivotGroupRange? Create(ExcelPivotGroupBy groupBy, PivotSourceColumn column, double? start, double? end, double? interval,
            DateTime? startDate, DateTime? endDate) {
            if (groupBy == ExcelPivotGroupBy.Range) {
                double low = double.MaxValue, high = double.MinValue;
                foreach (OdsCellValue value in column.ValuesByText.Values.SelectMany(values => values)) {
                    if (!TryGetPivotNumber(value, out double number)) continue;
                    low = Math.Min(low, number);
                    high = Math.Max(high, number);
                }
                double step = interval ?? 1;
                if (low > high || !(step > 0) || step > 9_000_000_000_000_000d || step < 1e-28) return null;
                double from = start ?? low, to = end ?? Math.Max(high, from + step);
                return Math.Abs(from) <= 9_000_000_000_000_000d && Math.Abs(to) <= 9_000_000_000_000_000d && to > from && (to - from) / step <= 100_000 ? new PivotGroupRange(groupBy, from, to, step, default, default) : null;
            }
            DateTime first = DateTime.MaxValue, last = DateTime.MinValue;
            foreach (OdsCellValue value in column.ValuesByText.Values.SelectMany(values => values)) {
                if (!TryGetPivotDate(value, out DateTime date)) continue;
                if (date < first) first = date;
                if (date > last) last = date;
            }
            if (first > last) return null;
            DateTime fromDate = startDate ?? first.Date;
            DateTime toDate = endDate ?? (last.Date < DateTime.MaxValue.Date ? last.Date.AddDays(1) : last);
            return toDate >= fromDate ? new PivotGroupRange(groupBy, 0, 0, interval ?? 1,
                DateTime.SpecifyKind(fromDate, DateTimeKind.Unspecified), DateTime.SpecifyKind(toDate, DateTimeKind.Unspecified)) : null;
        }

        internal int Count => 2 + _groupBy switch {
            ExcelPivotGroupBy.Range => ExcelSheet.TryGetNumericGroupSpan(_start, _end, _interval, out int span) ? span : 1,
            ExcelPivotGroupBy.Years => _endDate.Year - _startDate.Year + 1,
            ExcelPivotGroupBy.Quarters => 4,
            ExcelPivotGroupBy.Months => 12,
            ExcelPivotGroupBy.Days => _interval > 1 ? Math.Max(1, (int)Math.Ceiling((_endDate - _startDate).TotalDays / _interval)) : 366,
            ExcelPivotGroupBy.Hours => 24,
            _ => 60
        };

        /// <summary>The names of the groups as Excel writes them, when Excel or this library define them for every language alike.</summary>
        internal IReadOnlyList<string>? GetNames(string fieldName) => ExcelSheet.GetPivotGroupLabels(_groupBy == ExcelPivotGroupBy.Range
            ? ExcelPivotGrouping.Number(fieldName, _interval, _start, _end)
            : ExcelPivotGrouping.Date(fieldName, _groupBy, _startDate, _endDate));

        /// <summary>The position of a value among the groups, or -1 when it cannot be grouped.</summary>
        internal int IndexOf(OdsCellValue value) {
            if (_groupBy == ExcelPivotGroupBy.Range) {
                if (!TryGetPivotNumber(value, out double number)) return -1;
                return ExcelSheet.GetNumericGroupIndex(_start, _end, _interval, Count, number);
            }
            if (!TryGetPivotDate(value, out DateTime date)) return -1;
            if (date < _startDate) return 0;
            if (date > _endDate) return Count - 1;
            return _groupBy switch {
                ExcelPivotGroupBy.Years => date.Year - _startDate.Year + 1,
                ExcelPivotGroupBy.Quarters => (date.Month - 1) / 3 + 1,
                ExcelPivotGroupBy.Months => date.Month,
                // Excel numbers the days of a leap year, so 1 March has the same position in every year.
                ExcelPivotGroupBy.Days => _interval > 1 ? Math.Min((int)Math.Floor((date - _startDate).TotalDays / _interval) + 1, Count - 2)
                    : new DateTime(2000, date.Month, date.Day).DayOfYear,
                ExcelPivotGroupBy.Hours => date.Hour + 1,
                ExcelPivotGroupBy.Minutes => date.Minute + 1,
                _ => date.Second + 1
            };
        }
    }
}
