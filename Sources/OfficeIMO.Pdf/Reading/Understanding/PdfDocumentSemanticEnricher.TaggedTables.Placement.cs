namespace OfficeIMO.Pdf;

internal static partial class PdfDocumentSemanticEnricher {
    /// <summary>
    /// Moves the cells of rows with too few of them to the columns they stand in. Browsers leave out the cells that hold
    /// nothing, and without them every later value of the row would be counted one column too early.
    /// </summary>
    private static void PlaceIncompleteRows(List<TaggedGridRow> grid, int columnCount, PdfUnderstandingWorkBudget workBudget) {
        if (columnCount < 2) return;
        var left = new double[columnCount];
        var right = new double[columnCount];
        for (int column = 0; column < columnCount; column++) (left[column], right[column]) = (double.MaxValue, double.MinValue);
        var incomplete = new List<(TaggedGridRow Row, int[] Free)>();
        var covered = new int[columnCount];
        int coveredFrom = -1;
        foreach (TaggedGridRow row in grid) {
            workBudget.Consume(columnCount);
            // Copies of a header row on later pages repeat its cells.
            if (row.GridIndex <= coveredFrom) continue;
            coveredFrom = row.GridIndex;
            int[] free = Enumerable.Range(0, columnCount).Where(column => covered[column] == 0).ToArray();
            for (int column = 0; column < columnCount; column++) if (covered[column] > 0) covered[column]--;
            foreach (TaggedGridCell cell in row.Cells) {
                for (int column = cell.Column; column < Math.Min(columnCount, cell.Column + cell.ColumnSpan); column++) covered[column] = cell.RowSpan - 1;
            }
            if (row.Cells.Sum(static cell => (long)cell.ColumnSpan) < free.Length) {
                // Cells over several rows would move the cells of the rows below with them.
                if (row.Cells.Exists(static cell => cell.Resolved is not null) && row.Cells.TrueForAll(static cell => cell.RowSpan == 1)) incomplete.Add((row, free));
                continue;
            }
            foreach (TaggedGridCell cell in row.Cells) {
                if (cell.ColumnSpan != 1 || cell.Resolved is not TaggedTableCell text) continue;
                left[cell.Column] = Math.Min(left[cell.Column], text.Left);
                right[cell.Column] = Math.Max(right[cell.Column], text.Right);
            }
        }
        if (incomplete.Count == 0 || Array.Exists(right, static edge => edge == double.MinValue)) return;
        foreach ((TaggedGridRow row, int[] free) in incomplete) Place(row, free);

        // The placement in order with the least distance between texts and columns.
        void Place(TaggedGridRow row, int[] free) {
            int cells = row.Cells.Count, places = free.Length;
            workBudget.Consume((long)(cells + 1) * (places + 1));
            var cost = new double[cells + 1, places + 1];
            for (int cell = cells - 1; cell >= 0; cell--) {
                for (int place = places; place >= 0; place--) {
                    TaggedGridCell current = row.Cells[cell];
                    double skip = place < places ? cost[cell, place + 1] : double.PositiveInfinity;
                    double take = Fits(current, place) ? Distance(current, free[place]) + cost[cell + 1, place + current.ColumnSpan] : double.PositiveInfinity;
                    cost[cell, place] = Math.Min(take, skip);
                }
            }
            if (double.IsPositiveInfinity(cost[0, 0])) return;
            for (int cell = 0, place = 0; cell < cells; place++) {
                TaggedGridCell current = row.Cells[cell];
                if (!Fits(current, place) || Distance(current, free[place]) + cost[cell + 1, place + current.ColumnSpan] > cost[cell, place] + 0.01D) continue;
                current.Column = free[place];
                place += current.ColumnSpan - 1;
                cell++;
            }

            bool Fits(TaggedGridCell cell, int place) => place + cell.ColumnSpan <= places && free[place + cell.ColumnSpan - 1] - free[place] == cell.ColumnSpan - 1;
        }

        double Distance(TaggedGridCell cell, int column) {
            if (cell.Resolved is not TaggedTableCell text) return 0D;
            int last = column + cell.ColumnSpan - 1;
            double from = Math.Min(left[column], left[last]), to = Math.Max(right[column], right[last]);
            double outside = Math.Max(0D, from - text.Left) + Math.Max(0D, text.Right - to);
            double aligned = Math.Min(Math.Min(Math.Abs(text.Left - from), Math.Abs(text.Right - to)), Math.Abs((text.Left + text.Right) - (from + to)) / 2D);
            return outside * 2D + aligned;
        }
    }

    /// <summary>Joins the words that columns too narrow for them broke in two.</summary>
    private static void JoinBrokenWords(List<TaggedGridRow> rows, PdfUnderstandingWorkBudget workBudget) {
        var columns = new Dictionary<int, List<TaggedGridCell>>();
        foreach (TaggedGridRow row in rows) {
            foreach (TaggedGridCell cell in row.Cells) {
                workBudget.Consume();
                if (cell.Resolved is not { SourceLines.Count: > 1 }) continue;
                if (!columns.TryGetValue(cell.Column, out List<TaggedGridCell>? wrapped)) columns.Add(cell.Column, wrapped = new List<TaggedGridCell>());
                wrapped.Add(cell);
            }
        }
        foreach (List<TaggedGridCell> wrapped in columns.Values) {
            List<TableDetector.CellLine>[] lines = wrapped.Select(static cell => cell.Resolved!.Value.SourceLines
                .Select(static line => new TableDetector.CellLine(line.Text, line.XStart, line.XEnd)).ToList()).ToArray();
            workBudget.Consume(lines.Sum(static cell => (long)cell.Count));
            // Only the texts say how wide the column is.
            double end = lines.Max(static cell => cell.Max(static line => line.End));
            if (!TableDetector.BreaksWords(lines, _ => end, minimumWords: 3)) continue;
            for (int index = 0; index < wrapped.Count; index++) {
                TaggedTableCell text = wrapped[index].Resolved!.Value;
                wrapped[index].Resolved = text with { Text = TableDetector.JoinLines(lines[index], end) };
            }
        }
    }
}
