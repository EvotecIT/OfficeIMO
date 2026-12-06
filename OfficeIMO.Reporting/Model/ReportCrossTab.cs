namespace OfficeIMO.Reporting.Model;

internal enum ReportCrossTabGrouping { FieldValue, CalendarYear }

/// <summary>Evaluates a two-axis matrix over the prepared, selected rows of a dataset.</summary>
internal sealed record ReportCrossTab(string Dataset, string RowField, string ColumnField, string ValueField, bool Floating) {
    internal ReportCrossTabGrouping ColumnGrouping { get; init; }

    internal ReportCrossTabValues Evaluate(ReportScope scope, CancellationToken token) {
        var rowTotals = new Dictionary<ReportCrossTabKey, ReportNumericSum>();
        var columnTotals = new Dictionary<ReportCrossTabKey, ReportNumericSum>();
        var cells = new Dictionary<(ReportCrossTabKey, ReportCrossTabKey), ReportNumericSum>();
        var total = new ReportNumericSum();
        foreach (var record in scope.Dataset(Dataset)) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(4);
            var row = Key(ReportScope.Field(record, RowField), RowField, scope);
            var column = Key(ReportScope.Field(record, ColumnField), ColumnField, scope, ColumnGrouping);
            var value = ReportScope.Field(record, ValueField);
            Add(rowTotals, row, value);
            Add(columnTotals, column, value);
            Add(cells, (row, column), value);
            total.Add(value, ValueField);
        }

        var valueComparer = Comparer<ReportCrossTabKey>.Create((left, right) => {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            return (left.Value, right.Value) switch {
                (null, null) => 0,
                (null, _) => -1,
                (_, null) => 1,
                (int a, int b) => a.CompareTo(b),
                (string a, string b) => CompareText(a, b, scope),
                _ => throw new ReportException("REPORT_CROSS_TAB_AXIS", Dataset, "A cross-tab axis contains incompatible value types.")
            };
        });
        var rows = Sort(rowTotals.Keys);
        var columns = Sort(columnTotals.Keys);
        return new ReportCrossTabValues(rows, columns, cells, rowTotals, columnTotals, total, Floating, ValueField);

        ReportCrossTabKey[] Sort(IEnumerable<ReportCrossTabKey> keys) {
            var sorted = new SortedSet<ReportCrossTabKey>(valueComparer);
            foreach (var key in keys) {
                token.ThrowIfCancellationRequested();
                sorted.Add(key);
            }
            return sorted.ToArray();
        }

        void Add<TKey>(Dictionary<TKey, ReportNumericSum> sums, TKey key, object? value) where TKey : notnull {
            sums.TryGetValue(key, out var sum);
            sum.Add(value, ValueField);
            sums[key] = sum;
        }
    }

    private static ReportCrossTabKey Key(object? value, string field, ReportScope scope,
        ReportCrossTabGrouping grouping = ReportCrossTabGrouping.FieldValue) {
        if (grouping == ReportCrossTabGrouping.CalendarYear) {
            value = value switch {
                DateTime date => date.Year,
                null => null,
                _ => throw new ReportException("REPORT_CROSS_TAB_AXIS", field, "A calendar-year cross-tab axis requires a date.")
            };
        }
        if (value is not (null or string or int)) {
            throw new ReportException("REPORT_CROSS_TAB_AXIS", field, "A cross-tab axis requires text or a signed integer.");
        }
        if (value is string text) scope.SpendWork(text.Length);
        return new ReportCrossTabKey(value);
    }

    private static int CompareText(string left, string right, ReportScope scope) {
        scope.SpendWork((long)left.Length + right.Length);
        int comparison = scope.Culture.CompareInfo.Compare(left, right, System.Globalization.CompareOptions.None);
        return comparison != 0 ? comparison : StringComparer.Ordinal.Compare(left, right);
    }
}

internal readonly record struct ReportCrossTabKey(object? Value);

internal sealed record ReportCrossTabValues(IReadOnlyList<ReportCrossTabKey> Rows, IReadOnlyList<ReportCrossTabKey> Columns,
    IReadOnlyDictionary<(ReportCrossTabKey, ReportCrossTabKey), ReportNumericSum> Cells,
    IReadOnlyDictionary<ReportCrossTabKey, ReportNumericSum> RowTotals,
    IReadOnlyDictionary<ReportCrossTabKey, ReportNumericSum> ColumnTotals, ReportNumericSum Total, bool Floating, string ValueField) {
    internal object Value(int row, int column) {
        if (row == Rows.Count) {
            return column == Columns.Count ? Total.Value(Floating, ValueField) : ColumnTotals[Columns[column]].Value(Floating, ValueField);
        }
        if (column == Columns.Count) return RowTotals[Rows[row]].Value(Floating, ValueField);
        Cells.TryGetValue((Rows[row], Columns[column]), out var cell);
        return cell.Value(Floating, ValueField);
    }
}
