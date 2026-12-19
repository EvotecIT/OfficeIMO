namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static Dictionary<(int Row, int Column), ExcelPivotAggregateAccumulator[]> AggregateMaterializedHierarchy(
            ExcelSheet source, int firstRow, int lastRow, PivotHierarchyAxis rows, PivotHierarchyAxis columns,
            bool[] includedRows, bool[][]? measureIncludedRows, int[] measureColumns, int limit, CancellationToken token) {
            var groups = new Dictionary<(int Row, int Column), ExcelPivotAggregateAccumulator[]>();
            var values = new object?[measureColumns.Length];
            var errors = new bool[measureColumns.Length];
            int leafGroups = 0;
            for (int row = firstRow + 1; row <= lastRow; row++) {
                token.ThrowIfCancellationRequested();
                if (!includedRows[row - firstRow - 1]) continue;
                for (int measure = 0; measure < measureColumns.Length; measure++) {
                    if (measureIncludedRows != null && !measureIncludedRows[measure][row - firstRow - 1]) continue;
                    int column = measureColumns[measure];
                    ExcelCellData cell = source.GetCellValueSnapshot(row, column);
                    values[measure] = cell.Value;
                    errors[measure] = cell.Kind == ExcelCellDataKind.Error
                        || ((cell.Kind == ExcelCellDataKind.Formula || cell.Kind == ExcelCellDataKind.Blank)
                            && source.GetFormulaCell(row, column).ValueType == ExcelCellValueType.Error);
                }
                var rowLeaf = rows.Leaf(row - firstRow - 1);
                var columnLeaf = columns.Leaf(row - firstRow - 1);
                for (var rowNode = rowLeaf; rowNode != null; rowNode = rowNode.Parent) {
                    if (!rows.Displays(rowNode)) continue;
                    for (var columnNode = columnLeaf; columnNode != null; columnNode = columnNode.Parent) {
                        if (!columns.Displays(columnNode)) continue;
                        if (!groups.TryGetValue((rowNode.Id, columnNode.Id), out var group)) {
                            bool leaf = ReferenceEquals(rowNode, rowLeaf) && ReferenceEquals(columnNode, columnLeaf);
                            if (leaf && leafGroups >= 100_000 / measureColumns.Length)
                                throw new InvalidOperationException("The pivot exceeds 100,000 observed leaf aggregate states across its measures.");
                            if (groups.Count >= limit / measureColumns.Length)
                                throw PivotMaterializationLimit(limit, "The pivot aggregate states exceed the materialization budget.");
                            group = Enumerable.Range(0, measureColumns.Length).Select(_ => new ExcelPivotAggregateAccumulator()).ToArray();
                            groups.Add((rowNode.Id, columnNode.Id), group);
                            if (leaf) leafGroups++;
                        }
                        for (int measure = 0; measure < measureColumns.Length; measure++) {
                            if (measureIncludedRows == null || measureIncludedRows[measure][row - firstRow - 1])
                                group[measure].Add(values[measure], errors[measure]);
                        }
                    }
                }
            }
            return groups;
        }
    }
}
