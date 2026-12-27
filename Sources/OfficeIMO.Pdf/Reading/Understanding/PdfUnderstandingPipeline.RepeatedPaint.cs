namespace OfficeIMO.Pdf;

internal sealed partial class PdfUnderstandingPipeline {
    /// <summary>
    /// Leaves out copies of text painted again over itself, which producers do for a bolder look, a shadow or an outline.
    /// A copy has the same text, size, width and direction and lies closer than repeated letters or lines can.
    /// Like undecodable runs, copies stay in the raw evidence for inspection and redaction.
    /// </summary>
    private static IReadOnlyList<PdfTextSpan> FilterRepeatedPaint(PdfUnderstandingPageContext context, IReadOnlyList<PdfTextSpan> runs) {
        const double CellSize = MaximumCopyOffset;
        var cells = new Dictionary<(string Text, long X, long Y), List<int>>();
        var firstPaint = new Dictionary<int, int>();
        var kept = new Dictionary<int, int>();
        HashSet<int>? copies = null;
        for (int index = 0; index < runs.Count; index++) {
            context.ConsumeWork();
            PdfTextSpan run = runs[index];
            string text = run.Text.Trim();
            if (text.Length == 0 || !IsFinite(run.X) || !IsFinite(run.Y) || Math.Abs(run.X) > 1E9D || Math.Abs(run.Y) > 1E9D) continue;
            long cellX = (long)Math.Floor(run.X / CellSize), cellY = (long)Math.Floor(run.Y / CellSize);
            if (FindPainted(run, text, cellX, cellY) is int painted) {
                copies ??= new HashSet<int>();
                int first = firstPaint.TryGetValue(painted, out int known) ? known : painted;
                int best = kept.TryGetValue(first, out int chosen) ? chosen : first;
                // The tags of a document refer to one of the copies. Without tags, the visible one is the text to keep.
                bool keepsNew = Rank(run) > Rank(runs[best]);
                copies.Add(keepsNew ? best : index);
                if (keepsNew) kept[first] = index;
                // The next step of a shadow lies close to this one, but maybe not to the first.
                if (Math.Abs(run.X - runs[painted].X) < 0.1D && Math.Abs(run.Y - runs[painted].Y) < 0.1D) continue;
                firstPaint.Add(index, first);
            }
            if (!cells.TryGetValue((text, cellX, cellY), out List<int>? cell)) cells.Add((text, cellX, cellY), cell = new List<int>(1));
            cell.Add(index);
        }
        if (copies is null) return runs;
        context.ConsumeWork(runs.Count);
        return runs.Where((_, index) => !copies.Contains(index)).ToList().AsReadOnly();

        int? FindPainted(PdfTextSpan run, string text, long cellX, long cellY) {
            for (long x = cellX - 1; x <= cellX + 1; x++) {
                for (long y = cellY - 1; y <= cellY + 1; y++) {
                    if (!cells.TryGetValue((text, x, y), out List<int>? cell)) continue;
                    context.ConsumeWork(cell.Count);
                    foreach (int candidate in cell) {
                        if (LiesOver(runs[candidate], run)) return candidate;
                    }
                }
            }
            return null;
        }

        static int Rank(PdfTextSpan run) => (run.IsArtifactContent ? 0 : run.MarkedContentId.HasValue ? 4 : 2) + (run.IsVisible ? 1 : 0);
        static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
    }

    private const double MaximumCopyOffset = 6D;

    /// <summary>Whether one text is the other painted again over itself.</summary>
    internal static bool IsRepeatedPaint(PdfTextSpan first, PdfTextSpan second) =>
        LiesOver(first, second) && string.Equals(first.Text.Trim(), second.Text.Trim(), StringComparison.Ordinal);

    private static bool LiesOver(PdfTextSpan first, PdfTextSpan second) {
        double firstAdvance = Math.Abs(first.Advance), secondAdvance = Math.Abs(second.Advance);
        double reach = Math.Min(MaximumCopyOffset, Math.Min(second.FontSize * 0.2D, Math.Min(firstAdvance, secondAdvance) * 0.5D));
        return Math.Abs(first.X - second.X) <= reach && Math.Abs(first.Y - second.Y) <= reach &&
            Math.Abs(firstAdvance - secondAdvance) <= Math.Max(firstAdvance, secondAdvance) * 0.1D &&
            Math.Abs(first.FontSize - second.FontSize) <= second.FontSize * 0.05D &&
            Math.Abs(first.RotationDegrees - second.RotationDegrees) <= 1D;
    }
}
