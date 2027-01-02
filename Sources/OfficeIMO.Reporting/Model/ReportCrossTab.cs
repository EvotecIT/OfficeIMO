namespace OfficeIMO.Reporting.Model;

internal enum ReportCrossTabGrouping { FieldValue, CalendarYear, CalendarQuarter, CalendarMonth }
internal enum ReportCrossTabOperation { Sum, Average }

internal sealed record ReportCrossTabAxis(string Field, ReportCrossTabGrouping Grouping = ReportCrossTabGrouping.FieldValue);
internal sealed record ReportCrossTabMeasure(string Field, ReportCrossTabOperation Operation, bool Floating = false);

/// <summary>Evaluates row and column hierarchies over the prepared, selected rows of a dataset.</summary>
internal sealed record ReportCrossTab(string Dataset, IReadOnlyList<ReportCrossTabAxis> RowAxes,
    IReadOnlyList<ReportCrossTabAxis> ColumnAxes, IReadOnlyList<ReportCrossTabMeasure> Measures) {
    internal const string CalendarMonthDateFormat = "M'/'yyyy";

    internal ReportCrossTab(string dataset, string rowField, string columnField, string valueField, bool Floating,
        ReportCrossTabGrouping columnGrouping = ReportCrossTabGrouping.FieldValue)
        : this(dataset, [new(rowField)], [new(columnField, columnGrouping)], [new(valueField, ReportCrossTabOperation.Sum, Floating)]) { }

    internal string RowField => RowAxes[0].Field;
    internal string ColumnField => ColumnAxes[0].Field;
    internal ReportCrossTabGrouping ColumnGrouping => ColumnAxes[0].Grouping;
    internal string ValueField => Measures[0].Field;
    internal bool Floating => Measures[0].Floating;
    internal bool IsSimpleSum => RowAxes.Count == 1 && ColumnAxes.Count == 1
        && Measures.Count == 1 && Measures[0].Operation == ReportCrossTabOperation.Sum;

    internal ReportCrossTabValues Evaluate(ReportScope scope, CancellationToken token) {
        var cellTotals = new Dictionary<(ReportCrossTabMember Row, ReportCrossTabMember Column), ReportCrossTabAggregate[]>();
        var rowRoot = new ReportCrossTabMember(null, null);
        var columnRoot = new ReportCrossTabMember(null, null);
        // Ordinals within each path identify parts of the same original row. Add the row to every
        // intersection of its ancestors, including the grand total, so averages retain true counts.
        var rows = new ReportCrossTabMember[RowAxes.Count + 1];
        var columns = new ReportCrossTabMember[ColumnAxes.Count + 1];
        var amounts = new object?[Measures.Count];
        rows[0] = rowRoot;
        columns[0] = columnRoot;
        foreach (var record in scope.Dataset(Dataset)) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork((long)rows.Length * columns.Length * Measures.Count);
            BindPath(record, RowAxes, rows);
            BindPath(record, ColumnAxes, columns);
            for (int i = 0; i < Measures.Count; i++) amounts[i] = ReportScope.Field(record, Measures[i].Field);
            foreach (var row in rows) {
                foreach (var column in columns) {
                    if (!cellTotals.TryGetValue((row, column), out var totals)) {
                        totals = new ReportCrossTabAggregate[Measures.Count];
                        cellTotals.Add((row, column), totals);
                    }
                    for (int i = 0; i < totals.Length; i++) totals[i].Add(amounts[i], Measures[i].Field);
                }
            }
        }

        var comparer = Comparer<ReportCrossTabMember>.Create((left, right) => {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            return (left.Value, right.Value) switch {
                (null, null) => 0,
                (null, _) => -1,
                (_, null) => 1,
                (int a, int b) => a.CompareTo(b),
                (DateTime a, DateTime b) => a.CompareTo(b),
                (string a, string b) => CompareText(a, b, scope),
                _ => throw new ReportException("REPORT_CROSS_TAB_AXIS", Dataset, "A cross-tab axis contains incompatible value types.")
            };
        });
        return new ReportCrossTabValues(rowRoot, columnRoot, rowRoot.OrderedDescendants(comparer, token).ToArray(),
            columnRoot.OrderedDescendants(comparer, token).ToArray(), cellTotals, Measures);

        void BindPath(System.Data.DataRow record, IReadOnlyList<ReportCrossTabAxis> axes, ReportCrossTabMember[] path) {
            for (int i = 0; i < axes.Count; i++) {
                var axis = axes[i];
                var key = Key(ReportScope.Field(record, axis.Field), axis, scope);
                path[i + 1] = path[i].Child(key);
            }
        }
    }

    internal static object? Key(object? value, ReportCrossTabAxis axis, ReportScope scope) {
        if (axis.Grouping != ReportCrossTabGrouping.FieldValue) {
            value = value switch {
                DateTime date when axis.Grouping == ReportCrossTabGrouping.CalendarYear => date.Year,
                DateTime date when axis.Grouping == ReportCrossTabGrouping.CalendarQuarter => 1 + (date.Month - 1) / 3,
                DateTime date when axis.Grouping == ReportCrossTabGrouping.CalendarMonth => new DateTime(date.Year, date.Month, 1),
                null => null,
                _ => throw new ReportException("REPORT_CROSS_TAB_AXIS", axis.Field, "A calendar cross-tab axis requires a date.")
            };
        } else if (value is not (null or string or int)) {
            throw new ReportException("REPORT_CROSS_TAB_AXIS", axis.Field, "A cross-tab axis requires text or a signed integer.");
        }
        if (value is string text) scope.SpendWork(text.Length);
        return value;
    }

    private static int CompareText(string left, string right, ReportScope scope) {
        scope.SpendWork((long)left.Length + right.Length);
        int comparison = scope.Culture.CompareInfo.Compare(left, right, System.Globalization.CompareOptions.None);
        return comparison != 0 ? comparison : StringComparer.Ordinal.Compare(left, right);
    }
}

/// <summary>A group identified by its value and ancestor path, with a separate root for grand totals.</summary>
internal sealed class ReportCrossTabMember(ReportCrossTabMember? parent, object? value) {
    private Dictionary<Key, ReportCrossTabMember>? _children;
    private int _index;
    internal ReportCrossTabMember? Parent { get; } = parent;
    internal object? Value { get; } = value;
    internal int ChildCount => _children?.Count ?? 0;

    // The full path dictionary is already required for aggregation. Reuse it for
    // display formulas instead of searching the entire axis for every cell.
    internal int ChildIndex(object value) =>
        _children is not null && _children.TryGetValue(new Key(value), out var member) ? member._index : -1;

    internal ReportCrossTabMember Child(object? value) {
        _children ??= new();
        var key = new Key(value);
        if (!_children.TryGetValue(key, out var child)) {
            child = new ReportCrossTabMember(this, value);
            _children.Add(key, child);
        }
        return child;
    }

    internal IEnumerable<ReportCrossTabMember> OrderedDescendants(IComparer<ReportCrossTabMember> comparer, CancellationToken token) {
        if (_children is null) yield break;
        var sorted = new SortedSet<ReportCrossTabMember>(comparer);
        foreach (var child in _children.Values) {
            token.ThrowIfCancellationRequested();
            sorted.Add(child);
        }
        int index = 0;
        foreach (var child in sorted) {
            token.ThrowIfCancellationRequested();
            child._index = index++;
            yield return child;
            foreach (var descendant in child.OrderedDescendants(comparer, token)) yield return descendant;
        }
    }

    private readonly record struct Key(object? Value);
}

internal struct ReportCrossTabAggregate {
    private ReportNumericSum _sum;
    private int _count;

    internal void Add(object? value, string field) {
        _sum.Add(value, field);
        if (value is not null) _count++;
    }

    internal object Value(ReportCrossTabMeasure measure) {
        object total = _sum.Value(measure.Floating, measure.Field);
        if (measure.Operation != ReportCrossTabOperation.Average || _count == 0) return total;
        return measure.Floating ? (object)((double)total / _count) : (decimal)total / _count;
    }
}

internal sealed record ReportCrossTabValues(ReportCrossTabMember RowRoot, ReportCrossTabMember ColumnRoot,
    IReadOnlyList<ReportCrossTabMember> Rows, IReadOnlyList<ReportCrossTabMember> Columns,
    IReadOnlyDictionary<(ReportCrossTabMember Row, ReportCrossTabMember Column), ReportCrossTabAggregate[]> Cells,
    IReadOnlyList<ReportCrossTabMeasure> Measures) {
    internal object Value(int row, int column, int measure = 0) {
        var rowMember = row == Rows.Count ? RowRoot : Rows[row];
        var columnMember = column == Columns.Count ? ColumnRoot : Columns[column];
        var aggregate = Cells.TryGetValue((rowMember, columnMember), out var totals) ? totals[measure] : default;
        return aggregate.Value(Measures[measure]);
    }
}
