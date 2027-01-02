namespace OfficeIMO.Reporting.Model;

/// <summary>Addresses a summary in the full matrix, before the paginator cuts it into fragments.</summary>
internal sealed class ReportCrossTabCell(ReportCrossTabValues values, ReportCrossTabLayout layout, int row, int column) {
    internal int Row => row;
    internal int Column => column;
    internal int RowCount => values.Rows.Count + (layout.ShowColumnTotals ? 1 : 0);
    internal int ColumnCount => values.Columns.Count + (layout.ShowRowTotals ? 1 : 0);
    internal int SummaryCount => values.Measures.Count;

    internal object Value(int rowIndex, int columnIndex, int summaryIndex) {
        if ((uint)rowIndex >= (uint)RowCount || (uint)columnIndex >= (uint)ColumnCount ||
            (uint)summaryIndex >= (uint)SummaryCount) {
            throw new ReportException("REPORT_CROSS_TAB_INDEX", "Cross-tab", "The cell index is outside the matrix.");
        }
        // Display formulas address the underlying aggregate. Never run another cell's display formula.
        return values.Value(ReportCrossTabItem.DataIndex(rowIndex, values.Rows.Count, layout.ShowColumnTotals && layout.ColumnTotalsFirst),
            ReportCrossTabItem.DataIndex(columnIndex, values.Columns.Count, layout.ShowRowTotals && layout.RowTotalsFirst), summaryIndex);
    }

    internal int TotalIndex(bool rows) => rows
        ? !layout.ShowColumnTotals ? -1 : layout.ColumnTotalsFirst ? 0 : values.Rows.Count
        : !layout.ShowRowTotals ? -1 : layout.RowTotalsFirst ? 0 : values.Columns.Count;

    internal int GroupIndex(bool rows, int index) {
        if ((uint)index >= (uint)(rows ? RowCount : ColumnCount)) throw InvalidAxis();
        return index == TotalIndex(rows) ? 0 : 1;
    }

    // Display label numbers start at one and omit totals. Paths and cells instead
    // use zero-based physical positions, including any leading totals.
    internal string Label(bool rows, int index) {
        var members = rows ? values.Rows : values.Columns;
        if (index < 1 || index > members.Count || members[index - 1].Value is not string label)
            throw InvalidAxis();
        return label;
    }

    internal string CurrentLabel(bool rows) => Label(rows, (rows ? Row : Column) + (TotalIndex(rows) == 0 ? 0 : 1));

    internal int FindLabel(bool rows, string key, int start, ReportScope scope) {
        scope.SpendWork(1L + key.Length);
        int index = (rows ? values.RowRoot : values.ColumnRoot).ChildIndex(key) + 1;
        if (start < 1 || index < start) throw InvalidAxis();
        return index;
    }

    private static ReportException InvalidAxis() =>
        new("REPORT_CROSS_TAB_INDEX", "Cross-tab", "The requested axis member is unavailable.");

    internal int PathIndex(bool rows, object key, ReportCrossTabAxis axis, ReportScope scope) {
        scope.SpendWork(1);
        if (key is double number) {
            if (!(number >= int.MinValue && number <= int.MaxValue) || Math.Truncate(number) != number) return -1;
            key = (int)number;
        }
        var groupKey = ReportCrossTab.Key(key, axis, scope);
        int index = groupKey is null ? -1 : (rows ? values.RowRoot : values.ColumnRoot).ChildIndex(groupKey);
        return index < 0 || TotalIndex(rows) != 0 ? index : index + 1;
    }
}
