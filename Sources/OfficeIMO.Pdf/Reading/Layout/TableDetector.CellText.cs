namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    internal static string[] SplitBySplits(TextLayoutEngine.TextLine line, List<double> splits) {
        var cells = new string[splits.Count + 1];
        // One scratch list holds each column's spans in turn, in line order.
        var fragment = new List<PdfTextSpan>(line.Spans.Count);
        for (int cell = 0; cell < cells.Length; cell++) {
            fragment.Clear();
            foreach (PdfTextSpan span in line.Spans) {
                int column = 0;
                while (column < splits.Count && span.X >= splits[column]) column++;
                if (column == cell) fragment.Add(span);
            }
            cells[cell] = ComposeCell(fragment, line.ReadingDirection);
        }
        return cells;
    }

    private static string[] SplitByGaps(TextLayoutEngine.TextLine line) {
        var cells = new List<string>();
        var current = new List<PdfTextSpan>();
        foreach (PdfTextSpan span in line.Spans) {
            if (current.Count > 0) {
                PdfTextSpan previous = current[current.Count - 1];
                double gap = span.X - (previous.X + Math.Max(0D, previous.Advance));
                if (gap > GetCellGapThreshold(previous, span)) {
                    cells.Add(ComposeCell(current, line.ReadingDirection));
                    current = new List<PdfTextSpan>();
                }
            }
            current.Add(span);
        }
        if (current.Count > 0) cells.Add(ComposeCell(current, line.ReadingDirection));
        return cells.ToArray();
    }

    private static string ComposeCell(List<PdfTextSpan> spans, PdfReadingDirection direction) => spans.Count == 0
        ? string.Empty
        : TextLayoutEngine.BuildLineText(spans, CellTextOptions(direction)).Trim();

    private static readonly TextLayoutEngine.Options AutoCellText = new() { ReadingDirection = PdfReadingDirection.Auto };
    private static readonly TextLayoutEngine.Options LeftToRightCellText = new() { ReadingDirection = PdfReadingDirection.LeftToRight };
    private static readonly TextLayoutEngine.Options RightToLeftCellText = new() { ReadingDirection = PdfReadingDirection.RightToLeft };

    // The layout engine only reads these options, so one instance per direction serves every cell.
    private static TextLayoutEngine.Options CellTextOptions(PdfReadingDirection direction) => direction switch {
        PdfReadingDirection.Auto => AutoCellText,
        PdfReadingDirection.LeftToRight => LeftToRightCellText,
        PdfReadingDirection.RightToLeft => RightToLeftCellText,
        _ => new TextLayoutEngine.Options { ReadingDirection = direction }
    };

    private static double GetCellGapThreshold(PdfTextSpan previous, PdfTextSpan current) =>
        Math.Max(18D, Math.Max(previous.FontSize, current.FontSize) * 2D);

    private static double GetCompactCellGapThreshold(PdfTextSpan previous, PdfTextSpan current) =>
        Math.Max(6D, Math.Max(previous.FontSize, current.FontSize) * 0.75D);

    private static bool HasExplicitBoundarySpace(PdfTextSpan previous, PdfTextSpan current) =>
        previous.LogicalTrailingSpace || current.LogicalLeadingSpace ||
        (previous.Text.Length > 0 && char.IsWhiteSpace(previous.Text[previous.Text.Length - 1])) ||
        (current.Text.Length > 0 && char.IsWhiteSpace(current.Text[0]));
}
