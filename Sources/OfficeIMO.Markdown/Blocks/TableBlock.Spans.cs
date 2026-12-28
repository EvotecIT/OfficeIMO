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
