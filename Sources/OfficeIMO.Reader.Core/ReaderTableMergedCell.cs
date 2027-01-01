namespace OfficeIMO.Reader;

/// <summary>
/// A table cell that takes up several rows or columns. Its text is at <see cref="RowIndex"/> and <see cref="ColumnIndex"/>;
/// the other positions it covers are empty. In the header row they have a generated name or repeat the name of the cell.
/// </summary>
public sealed class ReaderTableMergedCell {
    /// <summary>Zero-based index in <see cref="ReaderTable.Rows"/>, or -1 for a cell of the header row in <see cref="ReaderTable.Columns"/>.</summary>
    public int RowIndex { get; set; }

    /// <summary>Zero-based column index.</summary>
    public int ColumnIndex { get; set; }

    /// <summary>Number of rows the cell takes up. A header cell counts the header row as its first one.</summary>
    public int RowSpan { get; set; } = 1;

    /// <summary>Number of columns the cell takes up.</summary>
    public int ColumnSpan { get; set; } = 1;
}

/// <summary>Maps the merged cells of a source grid to the rows a <see cref="ReaderTable"/> keeps.</summary>
internal static class ReaderTableMergedCells {
    /// <summary>
    /// Gives the merged cells of a table from the spans of its source grid. A span ends with the kept rows and columns.
    /// Spans that overlap an earlier one or cover a position with text of its own are left out, so no text is hidden.
    /// </summary>
    /// <param name="spans">Spans with the row in the source grid, header rows included.</param>
    /// <param name="headerRows">Rows above the first data row. Several rows are joined into one header, whose cells have no place in the grid.</param>
    /// <param name="columns">Column names of the table.</param>
    /// <param name="rows">Data rows of the table.</param>
    /// <param name="isGenerated">Whether a column got its name from the reader. Without it the name decides.</param>
    internal static IReadOnlyList<ReaderTableMergedCell> Create(
        IEnumerable<(int Row, int Column, int RowSpan, int ColumnSpan)> spans,
        int headerRows,
        IReadOnlyList<string> columns,
        IReadOnlyList<IReadOnlyList<string>> rows,
        Func<int, bool>? isGenerated = null) {
        var ordered = new List<(int Row, int Column, int RowSpan, int ColumnSpan)>();
        foreach ((int row, int column, int rowSpan, int columnSpan) in spans) {
            if (rowSpan < 1 || columnSpan < 1 || rowSpan == 1 && columnSpan == 1 || column < 0 || row < 0) continue;
            if (row < headerRows && headerRows != 1 || row - headerRows >= rows.Count) continue;
            ordered.Add((row - headerRows, column, rowSpan, columnSpan));
        }
        if (ordered.Count == 0) return Array.Empty<ReaderTableMergedCell>();
        ordered.Sort(static (first, second) => first.Row != second.Row ? first.Row.CompareTo(second.Row) : first.Column.CompareTo(second.Column));

        int columnCount = columns.Count;
        foreach (IReadOnlyList<string>? row in rows) columnCount = Math.Max(columnCount, row?.Count ?? 0);
        // For each column, the first row that no earlier cell takes. Rejected cells keep the positions they were checked
        // against, so the work stays within the size of the grid.
        var freeFrom = new int[columnCount];
        for (int column = 0; column < columnCount; column++) freeFrom[column] = -1;
        var result = new List<ReaderTableMergedCell>(ordered.Count);
        foreach ((int row, int column, int rowSpan, int columnSpan) in ordered) {
            if (column >= columnCount) continue;
            int endRow = (int)Math.Min(rows.Count, (long)row + rowSpan);
            int endColumn = (int)Math.Min(columnCount, (long)column + columnSpan);
            bool free = true;
            for (int covered = column; covered < endColumn; covered++) {
                if (freeFrom[covered] > row) {
                    free = false;
                    break;
                }
                freeFrom[covered] = row + 1;
            }
            if (!free || endRow - row == 1 && endColumn - column == 1) continue;
            for (int covered = column; covered < endColumn; covered++) freeFrom[covered] = endRow;
            if (HidesText(row, column, endRow, endColumn, columns, rows, isGenerated)) continue;
            result.Add(new ReaderTableMergedCell { RowIndex = row, ColumnIndex = column, RowSpan = endRow - row, ColumnSpan = endColumn - column });
        }
        return result.Count == 0 ? Array.Empty<ReaderTableMergedCell>() : result.ToArray();
    }

    /// <summary>The merged cells of a table that fit its rows and columns, whoever set them.</summary>
    internal static IReadOnlyList<ReaderTableMergedCell> Validate(ReaderTable table) =>
        table.MergedCells.Count == 0 ? table.MergedCells : Create(
            table.MergedCells.Where(static cell => cell is { RowIndex: >= -1 and < int.MaxValue })
                .Select(static cell => (cell.RowIndex + 1, cell.ColumnIndex, cell.RowSpan, cell.ColumnSpan)),
            1, table.Columns, table.Rows, table.HasGeneratedName);

    /// <summary>
    /// The merged cells of the rows from <paramref name="start"/> to <paramref name="end"/> (exclusive) as a table of their
    /// own, which repeats the header. The rest of a cell that begins in an earlier row has no first position there.
    /// </summary>
    internal static IReadOnlyList<ReaderTableMergedCell> Slice(IReadOnlyList<ReaderTableMergedCell> cells, int start, int end) {
        List<ReaderTableMergedCell>? result = null;
        foreach (ReaderTableMergedCell? cell in cells) {
            if (cell == null || cell.RowIndex >= end || cell.RowIndex >= 0 && cell.RowIndex < start) continue;
            bool header = cell.RowIndex < 0;
            int row = header ? -1 : cell.RowIndex - start;
            int rowSpan = header && start > 0 ? 1 : (int)Math.Min(end - start - row, (long)cell.RowSpan);
            if (rowSpan == 1 && cell.ColumnSpan == 1) continue;
            (result ??= new List<ReaderTableMergedCell>()).Add(new ReaderTableMergedCell {
                RowIndex = row, ColumnIndex = cell.ColumnIndex, RowSpan = rowSpan, ColumnSpan = cell.ColumnSpan
            });
        }
        return result == null ? Array.Empty<ReaderTableMergedCell>() : result.ToArray();
    }

    /// <summary>Whether a column has the name readers give to a column without one.</summary>
    internal static bool IsGeneratedColumnName(string? name, int index) {
        if (name == null || !name.StartsWith("Column", StringComparison.Ordinal)) return false;
        string number = (index + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
        return string.Equals(name, "Column " + number, StringComparison.Ordinal) || string.Equals(name, "Column" + number, StringComparison.Ordinal);
    }

    private static bool HidesText(int row, int column, int endRow, int endColumn, IReadOnlyList<string> columns, IReadOnlyList<IReadOnlyList<string>> rows,
        Func<int, bool>? isGenerated) {
        string? name = row < 0 && column < columns.Count ? columns[column] : null;
        for (int coveredRow = row; coveredRow < endRow; coveredRow++) {
            IReadOnlyList<string>? values = coveredRow < 0 ? columns : rows[coveredRow];
            for (int covered = coveredRow == row ? column + 1 : column; covered < endColumn && covered < (values?.Count ?? 0); covered++) {
                string text = values![covered];
                if (!string.IsNullOrWhiteSpace(text) && !(coveredRow < 0 && (text == name || (isGenerated?.Invoke(covered) ?? IsGeneratedColumnName(text, covered))))) return true;
            }
        }
        return false;
    }
}
