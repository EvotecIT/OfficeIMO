namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    internal static string[] SplitBySplits(TextLayoutEngine.TextLine line, List<double> splits) {
        var cells = new string[splits.Count + 1];
        IReadOnlyList<PdfTextSpan> spans = line.Spans;
        // Each span's column is the number of leading splits at or before its start; it is found once per span.
        // Spans then go to their columns in line order through one stable counting pass.
        int[] columns = System.Buffers.ArrayPool<int>.Shared.Rent(Math.Max(1, spans.Count));
        int[] starts = System.Buffers.ArrayPool<int>.Shared.Rent(cells.Length + 1);
        PdfTextSpan[] ordered = System.Buffers.ArrayPool<PdfTextSpan>.Shared.Rent(Math.Max(1, spans.Count));
        try {
            bool ascending = true;
            for (int index = 1; index < splits.Count && ascending; index++) ascending = splits[index - 1] <= splits[index];
            Array.Clear(starts, 0, cells.Length + 1);
            for (int index = 0; index < spans.Count; index++) {
                int column = ascending ? CountLeadingSplitsAtOrBefore(splits, spans[index].X) : ScanLeadingSplits(splits, spans[index].X);
                columns[index] = column;
                starts[column + 1]++;
            }
            for (int cell = 0; cell < cells.Length; cell++) starts[cell + 1] += starts[cell];
            for (int index = 0; index < spans.Count; index++) ordered[starts[columns[index]]++] = spans[index];
            // One scratch list holds each column's spans in turn, in line order.
            var fragment = new List<PdfTextSpan>(spans.Count);
            int begin = 0;
            for (int cell = 0; cell < cells.Length; cell++) {
                fragment.Clear();
                for (int index = begin; index < starts[cell]; index++) fragment.Add(ordered[index]);
                begin = starts[cell];
                cells[cell] = ComposeCell(fragment, line.ReadingDirection);
            }
        } finally {
            System.Buffers.ArrayPool<PdfTextSpan>.Shared.Return(ordered, clearArray: true);
            System.Buffers.ArrayPool<int>.Shared.Return(starts);
            System.Buffers.ArrayPool<int>.Shared.Return(columns);
        }
        return cells;
    }

    // The leading splits at or before x, scanning from the first: unordered splits stop at the first one past x.
    private static int ScanLeadingSplits(List<double> splits, double x) {
        int column = 0;
        while (column < splits.Count && x >= splits[column]) column++;
        return column;
    }

    // ScanLeadingSplits for ascending splits, by binary search.
    private static int CountLeadingSplitsAtOrBefore(List<double> splits, double x) {
        int low = 0, high = splits.Count;
        while (low < high) {
            int middle = low + (high - low) / 2;
            if (x >= splits[middle]) low = middle + 1;
            else high = middle;
        }
        return low;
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
