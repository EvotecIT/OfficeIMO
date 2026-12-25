namespace OfficeIMO.Rtf;

/// <summary>
/// The shared columns of a table whose rows each state their own cell edges. RTF has no column spans: a wide cell is one
/// whose right edge skips an edge of another row, so converters to formats with a grid derive the spans here.
/// </summary>
internal sealed class RtfTableGrid {
    // Rows of one table often state the same edge a few twips apart.
    private const int EdgeTolerance = 15;

    private RtfTableGrid(int[]? edges, int columnCount, RtfTableGridCell[][] rows) {
        Edges = edges;
        ColumnCount = columnCount;
        Rows = rows;
    }

    /// <summary>The column edges in twips, one more than the columns, or null when the rows do not state usable edges.</summary>
    internal IReadOnlyList<int>? Edges { get; }

    internal int ColumnCount { get; }

    /// <summary>The placement of each source cell, in the order of the source rows and cells.</summary>
    internal IReadOnlyList<IReadOnlyList<RtfTableGridCell>> Rows { get; }

    internal static RtfTableGrid Create(RtfTable table) {
        int[]? edges = ReadEdges(table);
        var rows = new RtfTableGridCell[table.Rows.Count][];
        int columnCount = 0;
        for (int rowIndex = 0; rowIndex < rows.Length; rowIndex++) {
            rows[rowIndex] = PlaceCells(table.Rows[rowIndex], edges);
            RtfTableGridCell? last = rows[rowIndex].LastOrDefault();
            if (last != null) columnCount = Math.Max(columnCount, last.Column + last.ColumnSpan);
        }
        for (int rowIndex = 0; rowIndex < rows.Length; rowIndex++) {
            foreach (RtfTableGridCell cell in rows[rowIndex]) {
                if (cell.Source.VerticalMerge != RtfTableCellMerge.First || cell.IsCovered) continue;
                int next = rowIndex + 1;
                while (next < rows.Length && TryCover(rows[next], cell)) next++;
                cell.RowSpan = next - rowIndex;
            }
        }
        return new RtfTableGrid(edges, edges == null ? columnCount : edges.Length - 1, rows);
    }

    private static int[]? ReadEdges(RtfTable table) {
        var positions = new List<int>();
        foreach (RtfTableRow row in table.Rows) {
            if (row.Cells.Count == 0) continue;
            int previous = row.LeftIndentTwips ?? 0;
            positions.Add(previous);
            foreach (RtfTableCell cell in row.Cells) {
                if (cell.RightBoundaryTwips is not int right || (long)right - previous <= EdgeTolerance) return null;
                positions.Add(right);
                previous = right;
            }
        }
        if (positions.Count == 0) return null;
        positions.Sort();
        var edges = new List<int> { positions[0] };
        foreach (int position in positions) {
            if ((long)position - edges[edges.Count - 1] > EdgeTolerance) edges.Add(position);
        }
        return edges.ToArray();
    }

    private static RtfTableGridCell[] PlaceCells(RtfTableRow row, int[]? edges) {
        var cells = new RtfTableGridCell[row.Cells.Count];
        int column = edges == null ? 0 : FindEdge(edges, row.LeftIndentTwips ?? 0);
        RtfTableGridCell? merged = null;
        for (int index = 0; index < cells.Length; index++) {
            RtfTableCell source = row.Cells[index];
            int end = edges == null ? column + 1 : FindEdge(edges, source.RightBoundaryTwips!.Value);
            var cell = new RtfTableGridCell(source, column, Math.Max(1, end - column));
            if (source.HorizontalMerge == RtfTableCellMerge.Continue && merged != null) {
                merged.ColumnSpan += cell.ColumnSpan;
                cell.IsCovered = true;
            } else {
                merged = source.HorizontalMerge == RtfTableCellMerge.First ? cell : null;
            }
            cells[index] = cell;
            column = Math.Max(column + 1, end);
        }
        return cells;
    }

    private static int FindEdge(int[] edges, int position) {
        int index = Array.BinarySearch(edges, position);
        return index >= 0 ? index : Math.Max(0, ~index - 1);
    }

    /// <summary>Hides the cells below a merged cell when they continue it over exactly the same columns.</summary>
    private static bool TryCover(RtfTableGridCell[] row, RtfTableGridCell owner) {
        int end = owner.Column + owner.ColumnSpan;
        int first = Array.FindIndex(row, cell => !cell.IsCovered && cell.Column >= owner.Column);
        if (first < 0 || row[first].Column != owner.Column) return false;
        int column = owner.Column;
        int index = first;
        for (; index < row.Length && column < end; index++) {
            RtfTableGridCell cell = row[index];
            if (cell.IsCovered) continue;
            if (cell.Source.VerticalMerge != RtfTableCellMerge.Continue) return false;
            column += cell.ColumnSpan;
        }
        if (column != end) return false;
        for (int covered = first; covered < index; covered++) row[covered].IsCovered = true;
        return true;
    }
}

internal sealed class RtfTableGridCell {
    internal RtfTableGridCell(RtfTableCell source, int column, int columnSpan) {
        Source = source;
        Column = column;
        ColumnSpan = columnSpan;
        OwnColumnSpan = columnSpan;
    }

    internal RtfTableCell Source { get; }

    internal int Column { get; }

    /// <summary>The columns the cell takes together with the cells merged into it.</summary>
    internal int ColumnSpan { get; set; }

    /// <summary>The columns between the cell's own edges.</summary>
    internal int OwnColumnSpan { get; }

    internal int RowSpan { get; set; } = 1;

    /// <summary>Whether a merged cell to the left or above takes the place of this one.</summary>
    internal bool IsCovered { get; set; }
}
