namespace OfficeIMO.Pdf;

internal static partial class PdfDocumentSemanticEnricher {
    private const double StackedLineTolerance = 2D;

    /// <summary>
    /// Parts the rows whose cells each hold a whole column of values: documents set a table by typing its rows as
    /// paragraphs below each other in the cells of one. Every cell has the same number of lines, each on the line of the
    /// others, with a label at the front and one figure on each line of the other cells.
    /// </summary>
    private static List<TaggedGridRow> SplitStackedRows(List<TaggedGridRow> grid, PdfUnderstandingWorkBudget workBudget) {
        List<(TaggedGridRow Row, int Lines)>? stacked = null;
        long coveredTo = -1;
        foreach (TaggedGridRow row in grid) {
            workBudget.Consume(row.Cells.Count + 1L);
            // Cells over several rows tell which rows there are.
            bool spanned = row.GridIndex <= coveredTo;
            foreach (TaggedGridCell cell in row.Cells) coveredTo = Math.Max(coveredTo, row.GridIndex + cell.RowSpan - 1L);
            if (!spanned && coveredTo <= row.GridIndex && CountStackedRows(row, workBudget) is var lines and > 1) (stacked ??= new()).Add((row, lines));
        }
        if (stacked is null) return grid;

        // Header rows that come again on a later page keep the number of the first ones, so the rows added before one follow
        // from its number and not from its place.
        stacked.Sort(static (one, other) => one.Row.GridIndex.CompareTo(other.Row.GridIndex));
        int[] indexes = stacked.ConvertAll(static split => split.Row.GridIndex).ToArray();
        var added = new int[indexes.Length + 1];
        var linesOf = new Dictionary<TaggedGridRow, int>(indexes.Length);
        for (int index = 0; index < indexes.Length; index++) {
            workBudget.Consume();
            added[index + 1] = added[index] + stacked[index].Lines - 1;
            linesOf[stacked[index].Row] = stacked[index].Lines;
        }
        var result = new List<TaggedGridRow>(grid.Count + added[indexes.Length]);
        foreach (TaggedGridRow row in grid) {
            workBudget.Consume();
            int before = Array.BinarySearch(indexes, row.GridIndex);
            row.GridIndex += added[before < 0 ? ~before : before];
            int lines = linesOf.TryGetValue(row, out int count) ? count : 0;
            if (lines == 0) result.Add(row);
            else for (int line = 0; line < lines; line++) result.Add(TakeLine(row, line, workBudget));
        }
        return result;
    }

    /// <summary>The number of rows a tagged row holds on its lines, or 0 when it is one row.</summary>
    private static int CountStackedRows(TaggedGridRow row, PdfUnderstandingWorkBudget workBudget) {
        if (row.IsHeader || row.Cells.Exists(static cell => cell.IsHeader && cell.Column > 0)) return 0;
        List<TaggedTableCell> cells = row.Cells.Where(static cell => cell.Resolved is not null).Select(static cell => cell.Resolved!.Value).ToList();
        if (cells.Count < 3) return 0;
        IReadOnlyList<PdfUnderstandingLine> labels = cells[0].SourceLines;
        int count = labels.Count;
        if (count < 2 || cells.Exists(cell => cell.SourceLines.Count != count)) return 0;
        workBudget.Consume((long)cells.Count * count);
        for (int line = 0; line < count; line++) {
            double baseline = labels[line].BaselineY;
            if (line > 0 && labels[line - 1].BaselineY - baseline <= StackedLineTolerance || !labels[line].Text.Any(char.IsLetter) ||
                cells.Exists(cell => Math.Abs(cell.SourceLines[line].BaselineY - baseline) > StackedLineTolerance)) return 0;
            for (int cell = 1; cell < cells.Count; cell++) {
                string text = cells[cell].SourceLines[line].Text.Trim();
                if (!TableDetector.IsFigure(text) && text is not ("-" or "\u2013" or "\u2014" or "\u2212")) return 0;
            }
        }
        // The lines can also be a label that wraps beside values with their share or error below them.
        if (count > 2) {
            for (int line = 1; line < count; line++) {
                if (!WrapsLabel(labels[line - 1], labels[line], cells[1].Left) ||
                    cells.Skip(1).Any(cell => !IsPlainFigure(cell.SourceLines[0].Text) || IsPlainFigure(cell.SourceLines[line].Text))) return count;
            }
            return 0;
        }
        return !WrapsLabel(labels[0], labels[1], cells[1].Left) &&
            cells.Skip(1).All(static cell => IsPlainFigure(cell.SourceLines[0].Text) == IsPlainFigure(cell.SourceLines[1].Text)) ? count : 0;
    }

    // A row of dots ends its label. Without one, the first word of the next line has to find no room beside it.
    private static bool WrapsLabel(PdfUnderstandingLine line, PdfUnderstandingLine next, double end) {
        string text = line.Text.Trim(), following = next.Text.Trim();
        if (text.EndsWith("...", StringComparison.Ordinal) || text.Length > 0 && text[text.Length - 1] == '\u2026') return false;
        int word = following.IndexOf(' ');
        double width = (next.XEnd - next.XStart) * (word < 0 ? 1D : (double)word / following.Length);
        return line.XEnd + width + line.FontSize > end;
    }

    private static bool IsPlainFigure(string text) => text.Trim() is { Length: > 0 } value && value[0] is not ('(' or '[' or '\u00B1') && value[value.Length - 1] != '%';

    private static TaggedGridRow TakeLine(TaggedGridRow row, int line, PdfUnderstandingWorkBudget workBudget) {
        var result = new TaggedGridRow(isHeader: false, row.GridIndex + line) { PageNumber = row.PageNumber };
        foreach (TaggedGridCell source in row.Cells) {
            var cell = new TaggedGridCell(source.Element, source.Column, rowSpan: 1, source.ColumnSpan, source.IsHeader);
            result.Cells.Add(cell);
            if (source.Resolved is not TaggedTableCell whole) continue;
            PdfUnderstandingLine text = whole.SourceLines[line];
            workBudget.Consume(whole.SourceRuns.Count);
            // The spaces between the lines belong to the line above them.
            double top = line == 0 ? double.PositiveInfinity : text.BaselineY + StackedLineTolerance;
            double bottom = line + 1 == whole.SourceLines.Count ? double.NegativeInfinity : whole.SourceLines[line + 1].BaselineY + StackedLineTolerance;
            PdfTextSpan[] runs = whole.SourceRuns.Where(run => run.Y <= top && run.Y > bottom).ToArray();
            cell.Resolved = new TaggedTableCell(text.Text, text.XStart, text.XEnd, text.BaselineY, text.BaselineY, new[] { text }, runs);
        }
        return result;
    }
}
