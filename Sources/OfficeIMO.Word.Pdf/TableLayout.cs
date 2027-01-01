namespace OfficeIMO.Word.Pdf {
    internal sealed class TableLayout {
        internal TableLayout(List<IReadOnlyList<WordTableCell>> rows, float[] columnWidths, int[] rowStartColumns, int[] rowTrailingColumns) {
            Rows = rows;
            ColumnWidths = columnWidths;
            RowStartColumns = rowStartColumns;
            RowTrailingColumns = rowTrailingColumns;
        }

        internal List<IReadOnlyList<WordTableCell>> Rows { get; }

        internal float[] ColumnWidths { get; }

        /// <summary>The source grid, when it gives every column that the rows use a positive width.</summary>
        internal float[]? StoredGridWidths { get; set; }

        /// <summary>The columns at the start of the source grid that no row uses, which this layout leaves out.</summary>
        internal int SkippedColumns { get; set; }

        /// <summary>The cells of hidden rows. Nothing of them is shown, but their widths size the columns like those of other cells.</summary>
        internal IReadOnlyList<(WordTableCell Cell, int Column, int ColumnSpan)> HiddenCells { get; set; } = Array.Empty<(WordTableCell, int, int)>();

        internal int[] RowStartColumns { get; }

        internal int[] RowTrailingColumns { get; }

        internal int GetRowStartColumn(int rowIndex) =>
            rowIndex >= 0 && rowIndex < RowStartColumns.Length
                ? RowStartColumns[rowIndex]
                : 0;

        internal int GetRowTrailingColumnCount(int rowIndex) =>
            rowIndex >= 0 && rowIndex < RowTrailingColumns.Length
                ? RowTrailingColumns[rowIndex]
                : 0;
    }
}

