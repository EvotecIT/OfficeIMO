using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

[PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
public partial class PowerPointTable {
    /// <summary>Enumerates visible anchors, including spans whose covered cells omit redundant merge flags.</summary>
    internal IEnumerable<(int Row, int Column, PowerPointTableCell Cell)> EnumerateAnchorCells() =>
        PlaceCells().Where(placed => !placed.Covered && !placed.Cell.IsMergedCell).Select(placed => (placed.Row, placed.Column, placed.Cell));

    /// <summary>Enumerates the stored cells that have a place in the grid, including the ones a span covers.</summary>
    internal IEnumerable<(int Row, int Column, PowerPointTableCell Cell)> EnumerateStoredCells() =>
        PlaceCells().Select(placed => (placed.Row, placed.Column, placed.Cell));

    /// <summary>Counts the grid positions in each row that no stored cell fills or spans, or returns null when every row is complete.</summary>
    internal int[]? CountMissingCells() {
        List<List<OfficeXmlNode>> rows = CellNodes();
        int columns = ColumnCount;
        if (rows.TrueForAll(cells => cells.Count >= columns)) return null;
        var filled = new bool[rows.Count, columns];
        foreach ((int row, int column, PowerPointTableCell cell, bool covered) in PlaceCells()) {
            filled[row, column] = true;
            if (covered || cell.IsMergedCell) continue;
            (int endRow, int endColumn) = SpanEnd(cell, row, column, rows.Count, columns);
            for (int spannedRow = row; spannedRow < endRow; spannedRow++) {
                for (int spanned = column; spanned < endColumn; spanned++) filled[spannedRow, spanned] = true;
            }
        }
        return Enumerable.Range(0, rows.Count)
            .Select(row => Enumerable.Range(0, columns).Count(column => !filled[row, column])).ToArray();
    }

    // A damaged table can have a row with fewer cells than the grid has columns. When such a row also leaves out the
    // placeholders of a span, its next cell belongs in the next free column rather than under the span.
    private IEnumerable<(int Row, int Column, PowerPointTableCell Cell, bool Covered)> PlaceCells() {
        List<List<OfficeXmlNode>> rows = CellNodes();
        int columns = ColumnCount;
        var coveredUntilRow = new int[columns];
        for (int row = 0; row < rows.Count; row++) {
            List<OfficeXmlNode> cells = rows[row];
            bool isShort = cells.Count < columns;
            int next = 0;
            for (int column = 0; column < columns && next < cells.Count; column++) {
                PowerPointTableCell cell = CellFor(cells[next]);
                bool covered = coveredUntilRow[column] > row;
                if (covered && isShort && !cell.IsMergedCell) continue;
                next++;
                if (!covered && !cell.IsMergedCell) {
                    (int endRow, int endColumn) = SpanEnd(cell, row, column, rows.Count, columns);
                    for (int spanned = column; spanned < endColumn; spanned++) coveredUntilRow[spanned] = endRow;
                }
                yield return (row, column, cell, covered);
            }
        }
    }

    private static (int Row, int Column) SpanEnd(PowerPointTableCell cell, int row, int column, int rows, int columns) {
        (int rowSpan, int columnSpan) = cell.Merge;
        return (row + Math.Min(rows - row, Math.Max(1, rowSpan)), column + Math.Min(columns - column, Math.Max(1, columnSpan)));
    }
}
