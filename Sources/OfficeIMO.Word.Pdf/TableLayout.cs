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

        /// <summary>Whether the stored widths hold even where they pass the text area or break a word.</summary>
        internal bool StoredWidthsAreFinal { get; set; }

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

