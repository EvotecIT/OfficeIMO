using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    /// <summary>The distinct values of one pivot source column. ODF names an item by the text of its cell, Excel by its value.</summary>
    private sealed class PivotSourceColumn {
        private readonly Dictionary<string, string> _textsByKey = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, OdsCellValue> _valuesByText = new(StringComparer.Ordinal);

        internal bool HasBlanks { get; private set; }
        internal IReadOnlyDictionary<string, OdsCellValue> ValuesByText => _valuesByText;

        internal static PivotSourceColumn Read(IReadOnlyList<OdsRowRun> rows, SpreadsheetRangeReference source, long column) {
            var result = new PivotSourceColumn();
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
                    if (!result._valuesByText.ContainsKey(text)) result._valuesByText.Add(text, value);
                    if (GetExcelItem(value) is string key && !result._textsByKey.ContainsKey(key)) result._textsByKey.Add(key, text);
                }
            }
            result.HasBlanks = filled < lastRow - firstRow + 1;
            return result;
        }

        /// <summary>The text of the cells that an Excel pivot item stands for, or null when no cell has its value any more.</summary>
        internal string? FindText(string excelItem) {
            if (excelItem.Length == 0) return HasBlanks ? string.Empty : null;
            if (_textsByKey.TryGetValue(excelItem, out string? text)) return text;
            if (bool.TryParse(excelItem, out bool boolean)) return _textsByKey.TryGetValue(boolean ? "1" : "0", out text) ? text : null;
            if (double.TryParse(excelItem, NumberStyles.Float, CultureInfo.InvariantCulture, out double number))
                return _textsByKey.TryGetValue(InvariantNumberText.Get(number), out text) ? text : null;
            return DateTime.TryParse(excelItem, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out DateTime date)
                && _textsByKey.TryGetValue(FormatDateItem(date), out text) ? text : null;
        }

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

        private static string FormatDateItem(DateTime date) =>
            DateTime.SpecifyKind(date, DateTimeKind.Unspecified).ToString("O", CultureInfo.InvariantCulture);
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
                foreach (OdsCellValue value in column.ValuesByText.Values) {
                    if (!TryGetPivotNumber(value, out double number)) continue;
                    low = Math.Min(low, number);
                    high = Math.Max(high, number);
                }
                double step = interval ?? 1;
                if (low > high || !(step > 0) || step > 9_000_000_000_000_000d || (decimal)step == 0) return null;
                double from = start ?? low, to = end ?? Math.Max(high, from + step);
                return Math.Abs(from) <= 9_000_000_000_000_000d && Math.Abs(to) <= 9_000_000_000_000_000d && to > from && (to - from) / step <= 100_000 ? new PivotGroupRange(groupBy, from, to, step, default, default) : null;
            }
            DateTime first = DateTime.MaxValue, last = DateTime.MinValue;
            foreach (OdsCellValue value in column.ValuesByText.Values) {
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
                return number < _start ? 0 : number > _end ? Count - 1
                    : Math.Min((ExcelSheet.IsIntegerNumericGroup(_start, _end, _interval) ? (int)Math.Floor((number - _start) / _interval)
                        : (int)decimal.Floor(((decimal)number - (decimal)_start) / (decimal)_interval)) + 1, Count - 2);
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
