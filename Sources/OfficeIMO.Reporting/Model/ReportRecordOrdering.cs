using System.Data;

namespace OfficeIMO.Reporting.Model;

internal sealed record ReportRecordSort(string Field, bool Descending, IComparer<string?>? TextComparer = null,
    Func<string, string>? TextOrderKey = null, bool IsCalendarDate = false);

/// <summary>Applies authored detail sort keys while keeping the input order for equal keys.</summary>
internal static class ReportRecordOrdering {
    internal static IReadOnlyList<DataRow> Apply(IReadOnlyList<DataRow> rows, DataColumnCollection columns,
        IReadOnlyList<ReportRecordSort> keys, ReportScope scope, CancellationToken token) {
        if (keys.Count == 0) return rows;

        // Reserve work for extracting and comparing the keys before allocating the ordered row array.
        int passes = 1;
        for (int count = rows.Count; count > 1; count = (count - 1) / 2 + 1) passes++;
        scope.SpendWork((long)rows.Count * passes * keys.Count);
        IOrderedEnumerable<DataRow>? ordered = null;
        foreach (var key in keys) {
            token.ThrowIfCancellationRequested();
            var column = columns[key.Field] ?? throw new ReportException("REPORT_FIELD_MISSING", key.Field,
                $"Sort field '{key.Field}' is not available in the current dataset.");
            Type? valueType = column.DataType == typeof(object) ? null : column.DataType;
            var comparer = new KeyComparer(key.TextComparer ?? StringComparer.Ordinal);
            object? ReadKey(DataRow row) {
                token.ThrowIfCancellationRequested();
                object value = row[column];
                if (value is DBNull) return null;
                valueType ??= value.GetType();
                if (valueType != value.GetType()) {
                    throw new ReportException("REPORT_SORT_VALUE", key.Field, "A sort key requires one supported scalar type.");
                }
                if (value is string text) {
                    scope.SpendWork(text.Length);
                    return key.TextOrderKey is { } normalize ? normalize(text) : text;
                }
                if (value is double number && (double.IsInfinity(number) || double.IsNaN(number)) ||
                    value is float single && (float.IsInfinity(single) || float.IsNaN(single))) {
                    throw new ReportException("REPORT_SORT_VALUE", key.Field, "A Number sort key must be finite.");
                }
                if (key.IsCalendarDate && value is DateTime date) return date.Date;
                return value;
            }
            ordered = ordered is null
                ? (key.Descending ? rows.OrderByDescending(ReadKey, comparer) : rows.OrderBy(ReadKey, comparer))
                : (key.Descending ? ordered.ThenByDescending(ReadKey, comparer) : ordered.ThenBy(ReadKey, comparer));
        }
        var sorted = ordered!.ToArray();
        token.ThrowIfCancellationRequested();
        return sorted;
    }

    private sealed class KeyComparer(IComparer<string?> text) : IComparer<object?> {
        public int Compare(object? left, object? right) => left is string || right is string
            ? text.Compare((string?)left, (string?)right) : Comparer<object?>.Default.Compare(left, right);
    }
}
