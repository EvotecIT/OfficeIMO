namespace OfficeIMO.Markdown;

public sealed partial class TableBlock {
    /// <summary>
    /// Body rows directly below the header that belong to it, as in a table with grouped columns. Markdown text has one
    /// header row, so they are written there as the first body rows; formats with taller headers keep them in the header.
    /// </summary>
    internal int AdditionalHeaderRowCount { get; set; }

    /// <summary>The header rows of the table, counting <see cref="AdditionalHeaderRowCount"/>.</summary>
    internal int HeaderRowCount => Headers.Count == 0 ? 0 : 1 + Math.Min(AdditionalHeaderRowCount, Rows.Count);

    /// <summary>
    /// Places the cells of a table with merged cells in its columns, header row first. Each row lists, per column, the index of
    /// the cell that starts there, or -1 for a column that a merged cell covers or the row does not reach.
    /// Returns <see langword="null"/> when no cell is merged and the cells already stand in their columns.
    /// </summary>
    internal IReadOnlyList<int[]>? LayOutMergedCells() =>
        StructuredContentSignature.HasValue && HasMergedCells() && StructuredContentSignature.Value == ComputeContentSignature()
            ? LayOutMergedCellsCore()
            : null;

    /// <summary>
    /// Lists the cells of a table with merged cells for formats that write each row cell by cell, header row first. Columns that a
    /// merged cell covers are left out, columns without content get an empty cell, and a merged cell stays inside the table and
    /// clear of its neighbors. Returns <see langword="null"/> when <see cref="LayOutMergedCells"/> does. The rows are placed while
    /// they are read, so that a writer with a limit can stop at a table that has far more columns than cells.
    /// </summary>
    internal IEnumerable<IReadOnlyList<PlacedCell>>? PlaceMergedCells() => LayOutMergedCells() is { } layout ? PlaceRows(layout) : null;

    private IEnumerable<IReadOnlyList<PlacedCell>> PlaceRows(IReadOnlyList<int[]> layout) {
        int headerOffset = Headers.Count > 0 ? 1 : 0;
        // Per column, the first row that no cell from above covers.
        var coveredUntil = new int[layout.Count == 0 ? 0 : layout[0].Length];
        for (int rowIndex = 0; rowIndex < layout.Count; rowIndex++) {
            int[] columns = layout[rowIndex];
            IReadOnlyList<TableCell>? source = rowIndex < headerOffset ? StructuredHeaders : StructuredRows != null && rowIndex - headerOffset < StructuredRows.Count ? StructuredRows[rowIndex - headerOffset] : null;
            var row = new List<PlacedCell>();
            for (int column = 0; column < columns.Length;) {
                if (coveredUntil[column] > rowIndex) {
                    column++;
                    continue;
                }

                TableCell? cell = columns[column] < 0 ? null : source![columns[column]];
                int columnSpan = 1;
                while (columnSpan < (cell?.ColumnSpan ?? 1) && column + columnSpan < columns.Length && coveredUntil[column + columnSpan] <= rowIndex) columnSpan++;
                int rowSpan = Math.Min(cell?.RowSpan ?? 1, layout.Count - rowIndex);
                row.Add(new PlacedCell(cell, columns[column], column, columnSpan, rowSpan));
                for (int offset = 0; offset < columnSpan; offset++) coveredUntil[column + offset] = rowIndex + rowSpan;
                column += columnSpan;
            }

            yield return row;
        }
    }

    /// <summary>A cell of <see cref="PlaceMergedCells"/>.</summary>
    internal readonly struct PlacedCell {
        internal PlacedCell(TableCell? cell, int index, int column, int columnSpan, int rowSpan) {
            Cell = cell;
            Index = index;
            Column = column;
            ColumnSpan = columnSpan;
            RowSpan = rowSpan;
        }

        /// <summary>The source cell, or <see langword="null"/> for a column without content.</summary>
        internal TableCell? Cell { get; }
        /// <summary>The position of <see cref="Cell"/> in its source row, or -1.</summary>
        internal int Index { get; }
        internal int Column { get; }
        internal int ColumnSpan { get; }
        internal int RowSpan { get; }
    }

    private bool HasMergedCells() => HasMergedCell(StructuredHeaders) || StructuredRows?.Exists(HasMergedCell) == true;

    private static bool HasMergedCell(IReadOnlyList<TableCell>? row) {
        for (int i = 0; i < (row?.Count ?? 0); i++) {
            if (row![i] is { } cell && (cell.ColumnSpan > 1 || cell.RowSpan > 1)) return true;
        }

        return false;
    }

    private IReadOnlyList<int[]> LayOutMergedCellsCore() {
        var placed = new List<List<int>>();
        var openRowSpans = new List<int>();
        int columnCount = Math.Min(Alignments.Count, MaxEffectiveColumnCount);
        if (Headers.Count > 0) PlaceRow(StructuredHeaders);
        for (int rowIndex = 0; rowIndex < Rows.Count; rowIndex++) {
            PlaceRow(StructuredRows != null && rowIndex < StructuredRows.Count ? StructuredRows[rowIndex] : null);
        }

        var layout = new int[placed.Count][];
        for (int rowIndex = 0; rowIndex < layout.Length; rowIndex++) {
            var columns = new int[columnCount];
            for (int column = 0; column < columnCount; column++) {
                columns[column] = column < placed[rowIndex].Count ? placed[rowIndex][column] : -1;
            }

            layout[rowIndex] = columns;
        }

        return layout;

        void PlaceRow(IReadOnlyList<TableCell>? cells) {
            var columns = new List<int>();
            for (int cellIndex = 0; cellIndex < (cells?.Count ?? 0) && columns.Count < MaxEffectiveColumnCount; cellIndex++) {
                while (columns.Count < openRowSpans.Count && openRowSpans[columns.Count] > 0) columns.Add(-1);
                int columnSpan = Math.Min(cells![cellIndex]?.ColumnSpan ?? 1, MaxEffectiveColumnCount - columns.Count);
                int rowSpan = cells[cellIndex]?.RowSpan ?? 1;
                for (int offset = 0; offset < columnSpan; offset++) {
                    int column = columns.Count;
                    while (openRowSpans.Count <= column) openRowSpans.Add(0);
                    openRowSpans[column] = Math.Max(openRowSpans[column], rowSpan);
                    columns.Add(offset == 0 ? cellIndex : -1);
                }
            }

            for (int column = 0; column < openRowSpans.Count; column++) {
                if (openRowSpans[column] > 0) openRowSpans[column]--;
            }

            columnCount = Math.Max(columnCount, columns.Count);
            placed.Add(columns);
        }
    }
}
