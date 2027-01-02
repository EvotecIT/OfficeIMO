namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    /// <summary>
    /// Recovers labelled tables directly from complete ordinary stroke grids when
    /// text alignment found no table. The existing collector owns visibility and
    /// paint admission; merged, competing or incompletely bounded cells decline.
    /// </summary>
    internal static List<PdfStructuredTable> RecoverClosedRulingTables(PdfPageTableCandidates candidates) {
        PdfUnderstandingPageContext context = candidates.Context;
        IReadOnlyList<PdfTableRuling> rulings = candidates.Rulings;
        var result = new List<PdfStructuredTable>();
        (List<PdfTableRuling> horizontal, List<PdfTableRuling> vertical) = candidates.GetMergedRulings();
        var groups = new List<List<PdfTableRuling>>();
        foreach (PdfTableRuling line in horizontal) {
            context.ConsumeWork();
            List<PdfTableRuling>? group = null;
            foreach (List<PdfTableRuling> candidate in groups) {
                context.ConsumeWork();
                if (Near(line.Left, candidate[0].Left) && Near(line.Right, candidate[0].Right)) {
                    group = candidate;
                    break;
                }
            }
            if (group == null) { group = new List<PdfTableRuling>(); groups.Add(group); }
            group.Add(line);
        }
        foreach (List<PdfTableRuling> group in groups) {
            if (group.Count < 3) continue;
            double left = group[0].Left, right = group[0].Right;
            foreach (PdfTableRuling edge in vertical) {
                context.ConsumeWork();
                if (!Near(edge.Left, left)) continue;
                bool closedRight = false;
                foreach (PdfTableRuling other in vertical) {
                    context.ConsumeWork();
                    if (Near(other.Left, right) && Near(other.Top, edge.Top) && Near(other.Bottom, edge.Bottom)) {
                        closedRight = true;
                        break;
                    }
                }
                if (!closedRight) continue;
                var columns = new List<double>();
                foreach (PdfTableRuling line in vertical) {
                    context.ConsumeWork();
                    if (Near(line.Top, edge.Top) && Near(line.Bottom, edge.Bottom) &&
                        line.Left >= left - RulingTolerance && line.Left <= right + RulingTolerance) columns.Add(line.Left);
                }
                double[] x = DistinctRulingCoordinates(columns, context);
                var rows = new List<double>();
                foreach (PdfTableRuling line in group) {
                    context.ConsumeWork();
                    if (line.Top <= edge.Top + RulingTolerance && line.Top >= edge.Bottom - RulingTolerance) rows.Add(line.Top);
                }
                double[] y = DistinctRulingCoordinates(rows, context);
                Array.Reverse(y);
                if (x.Length < 3 || x.Length > MaximumPositionedRecoveryColumns + 1 || y.Length < 3 ||
                    (long)(x.Length - 1) * (y.Length - 1) > MaximumPositionedRecoveryCells ||
                    !Near(y[0], edge.Top) || !Near(y[y.Length - 1], edge.Bottom) ||
                    !HasOnlyGridRulings(rulings, x, y, context)) continue;
                PdfStructuredTable? table = BuildClosedRulingTable(candidates, x, y);
                if (table != null) result.Add(table);
            }
        }
        return PdfAdvancedUnderstandingStages.CopyAndSort(context, result, static (first, second) => {
            int top = second.YTop.CompareTo(first.YTop);
            return top != 0 ? top : first.Columns[0].From.CompareTo(second.Columns[0].From);
        }).ToList();
    }

    internal static List<PdfTableRuling> MergeRulingSegments(IReadOnlyList<PdfTableRuling> rulings,
        bool horizontal, PdfUnderstandingPageContext context) {
        PdfTableRuling[] sorted = System.Buffers.ArrayPool<PdfTableRuling>.Shared.Rent(Math.Max(1, rulings.Count));
        try {
            int count = 0;
            foreach (PdfTableRuling line in rulings) {
                context.ConsumeWork();
                if (line.Horizontal == horizontal) sorted[count++] = line;
            }
            // Charges the copy a separate sorted array would make.
            if (count > 0) context.ConsumeWork(count);
            PdfAdvancedUnderstandingStages.SortInPlace(context, sorted, 0, count,
                horizontal ? s_horizontalSegmentOrder : s_verticalSegmentOrder);
            var result = new PdfTableRulingBuffer(count);
            for (int groupStart = 0; groupStart < count;) {
                double coordinate = horizontal ? sorted[groupStart].Top : sorted[groupStart].Left;
                int groupEnd = groupStart + 1;
                while (groupEnd < count && Near(horizontal ? sorted[groupEnd].Top : sorted[groupEnd].Left, coordinate)) {
                    context.ConsumeWork();
                    groupEnd++;
                }
                // Nearby axes can arrive in the opposite interval order. Sort within
                // one axis group before joining; never bridge a disconnected interval.
                context.ConsumeWork(groupEnd - groupStart);
                PdfAdvancedUnderstandingStages.SortInPlace(context, sorted, groupStart, groupEnd - groupStart,
                    horizontal ? s_horizontalIntervalOrder : s_verticalIntervalOrder);
                double start = horizontal ? sorted[groupStart].Left : sorted[groupStart].Bottom;
                double end = horizontal ? sorted[groupStart].Right : sorted[groupStart].Top;
                for (int index = groupStart + 1; index < groupEnd; index++) {
                    context.ConsumeWork();
                    PdfTableRuling line = sorted[index];
                    double from = horizontal ? line.Left : line.Bottom, to = horizontal ? line.Right : line.Top;
                    if (from <= end + RulingTolerance) end = Math.Max(end, to);
                    else {
                        result.Add(CreateSegment(horizontal, coordinate, start, end));
                        start = from; end = to;
                    }
                }
                result.Add(CreateSegment(horizontal, coordinate, start, end));
                groupStart = groupEnd;
            }
            return result.ToList();
        } finally {
            System.Buffers.ArrayPool<PdfTableRuling>.Shared.Return(sorted);
        }
    }

    private static PdfTableRuling CreateSegment(bool horizontal, double coordinate, double start, double end) =>
        horizontal ? new PdfTableRuling(start, coordinate, end, coordinate) : new PdfTableRuling(coordinate, start, coordinate, end);

    private static readonly Comparison<PdfTableRuling> s_horizontalSegmentOrder = static (a, b) => {
        int axis = a.Top.CompareTo(b.Top);
        return axis != 0 ? axis : a.Left.CompareTo(b.Left);
    };
    private static readonly Comparison<PdfTableRuling> s_verticalSegmentOrder = static (a, b) => {
        int axis = a.Left.CompareTo(b.Left);
        return axis != 0 ? axis : a.Bottom.CompareTo(b.Bottom);
    };
    private static readonly Comparison<PdfTableRuling> s_horizontalIntervalOrder = static (a, b) => a.Left.CompareTo(b.Left);
    private static readonly Comparison<PdfTableRuling> s_verticalIntervalOrder = static (a, b) => a.Bottom.CompareTo(b.Bottom);

    // string.Join(" ", lines.Select(line => line.Text)) without the iterator.
    private static string JoinLineText(List<TextLayoutEngine.TextLine> lines) {
        if (lines.Count == 1) return lines[0].Text ?? string.Empty;
        var texts = new string[lines.Count];
        for (int index = 0; index < lines.Count; index++) texts[index] = lines[index].Text;
        return string.Join(" ", texts);
    }

    private static PdfStructuredTable? BuildClosedRulingTable(PdfPageTableCandidates candidates, double[] x, double[] y) {
        PdfUnderstandingPageContext context = candidates.Context;
        int columnCount = x.Length - 1, rowCount = y.Length - 1;
        var cells = new List<PdfTextSpan>?[rowCount * columnCount];
        foreach (PdfTextSpan span in candidates.GetGridSpans()) {
            double end = span.X + Math.Max(0D, span.Advance);
            if (end < x[0] || span.X > x[x.Length - 1] || span.Y > y[0] || span.Y < y[y.Length - 1]) continue;
            if (!span.CanProjectCompleteText(context.Height)) return null;
            int row = -1, column = -1;
            for (int index = 0; index < rowCount; index++) {
                context.ConsumeWork();
                if (span.Y < y[index] - RulingTolerance && span.Y > y[index + 1] + RulingTolerance) { row = index; break; }
            }
            for (int index = 0; index < columnCount; index++) {
                context.ConsumeWork();
                if (span.X >= x[index] - RulingTolerance && end <= x[index + 1] + RulingTolerance) { column = index; break; }
            }
            // Crossing a ruling is ambiguous; do not manufacture text slices.
            if (row < 0 || column < 0) return null;
            int cell = row * columnCount + column;
            (cells[cell] ??= new List<PdfTextSpan>()).Add(span);
        }
        var table = new PdfStructuredTable { Kind = "closed-ruling-cells", YTop = y[0], YBottom = y[y.Length - 1] };
        for (int column = 0; column < columnCount; column++) table.MutableColumns.Add(new PdfStructuredTableColumn { From = x[column], To = x[column + 1] });
        var sourceLines = new List<TextLayoutEngine.TextLine>();
        var sourceRuns = new List<PdfTextSpan>();
        var baselines = new List<(double Y, int Column)>();
        var figures = new List<(double Y, int Column)>();
        TextLayoutEngine.Options? cellOptions = null;
        var texts = new string[rowCount][];
        var runsByRow = new List<PdfTextSpan>[rowCount];
        var wrappedCells = new List<(int Row, List<CellLine> Lines)>?[columnCount];
        int foldedRows = 0, textRows = 0;
        for (int row = 0; row < rowCount; row++) {
            var values = new string[columnCount];
            var rowRuns = new List<PdfTextSpan>();
            int filled = 0, multiLine = 0, stacked = 0;
            bool labelWraps = false;
            baselines.Clear();
            figures.Clear();
            for (int column = 0; column < columnCount; column++) {
                context.ConsumeWork();
                List<PdfTextSpan>? runs = cells[row * columnCount + column];
                if (runs == null) { values[column] = string.Empty; continue; }
                if (runs.Count == 1) {
                    // A one-run cell is one line of that run, at its layout baseline; line layout charges the run.
                    context.ConsumeWork();
                    values[column] = TextLayoutEngine.BuildSingleSpanLineText(runs[0]);
                    baselines.Add((runs[0].LogicalLayoutY, column));
                    rowRuns.AddRange(runs);
                    filled++;
                    continue;
                }
                List<TextLayoutEngine.TextLine> cellLines = TextLayoutEngine.BuildLines(runs, cellOptions ??= context.LayoutOptions.ToEngineOptions(),
                    context.ConsumeWorkCallback, context.CancellationCheck);
                values[column] = JoinLineText(cellLines);
                foreach (TextLayoutEngine.TextLine line in cellLines) baselines.Add((line.Y, column));
                if (cellLines.Count > 1) {
                    multiLine++;
                    AddWrappedCell(wrappedCells, row, column, cellLines);
                    bool wraps = WrapsInCell(cellLines, x[column], x[column + 1], out _);
                    if (!wraps) stacked++;
                    if (HoldsFigures(cellLines)) {
                        foreach (TextLayoutEngine.TextLine line in cellLines) figures.Add((line.Y, column));
                    }
                    else if (figures.Count == 0 && wraps) labelWraps = true;
                }
                rowRuns.AddRange(runs);
                filled++;
            }
            if (filled > 0) textRows++;
            // Lines of figures are rows of their own, which RecoverRulingLatticeTables tells apart.
            if (table.Rows.Count > 0 && !labelWraps && StacksFigures(baselines, figures, rowRuns, context)) return null;
            // The header row's cells may all wrap to the same lines; only body rows can be folded data, and not
            // those where most multi-line cells wrap (see RecoverRulingLatticeTables).
            if (table.Rows.Count > 0 && stacked * 2 >= multiLine && IsFoldedRow(baselines, CountLongestCell(baselines), filled)) foldedRows++;
            table.MutableRows.Add(values);
            texts[row] = values;
            runsByRow[row] = rowRuns;
            sourceRuns.AddRange(rowRuns);
        }
        // Data rows without rules between them would fold into one cell row (see RecoverRulingLatticeTables).
        if (sourceRuns.Count == 0 || !LooksLikeHeaderRow(table.Rows[0]) || foldedRows * 3 >= textRows) return null;
        JoinBrokenWords(texts, wrappedCells, x);
        for (int row = 0; row < rowCount; row++) {
            sourceLines.Add(new TextLayoutEngine.TextLine((y[row] + y[row + 1]) / 2D, x[0], x[x.Length - 1], string.Join(" ", texts[row]), runsByRow[row]));
        }
        table.SourceLines = sourceLines;
        table.SourceRuns = sourceRuns;
        return table;
    }
}
