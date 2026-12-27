namespace OfficeIMO.Pdf;

internal sealed partial class PdfUnderstandingPipeline {
    /// <summary>
    /// Leaves out copies of text painted again over itself, which producers do for a bolder look, a shadow or an outline.
    /// A copy has the same text, size, width and direction and lies closer than repeated letters or lines can.
    /// Like undecodable runs, copies stay in the raw evidence for inspection and redaction.
    /// </summary>
    private static IReadOnlyList<PdfTextSpan> FilterRepeatedPaint(PdfUnderstandingPageContext context, IReadOnlyList<PdfTextSpan> runs) {
        const double CellSize = 6D;
        var cells = new Dictionary<(string Text, long X, long Y), List<int>>();
        HashSet<int>? copies = null;
        for (int index = 0; index < runs.Count; index++) {
            context.ConsumeWork();
            PdfTextSpan run = runs[index];
            string text = run.Text.Trim();
            if (text.Length == 0 || !IsFinite(run.X) || !IsFinite(run.Y) || Math.Abs(run.X) > 1E9D || Math.Abs(run.Y) > 1E9D) continue;
            long cellX = (long)Math.Floor(run.X / CellSize), cellY = (long)Math.Floor(run.Y / CellSize);
            if (FindOriginal(run, text, cellX, cellY) is { } original) {
                copies ??= new HashSet<int>();
                // The tags of a document refer to one of the copies. Without tags, the visible one is the text to keep.
                bool keepsNew = Rank(run) > Rank(runs[original.Cell[original.Position]]);
                copies.Add(keepsNew ? original.Cell[original.Position] : index);
                if (keepsNew) original.Cell[original.Position] = index;
                continue;
            }
            if (!cells.TryGetValue((text, cellX, cellY), out List<int>? cell)) cells.Add((text, cellX, cellY), cell = new List<int>(1));
            cell.Add(index);
        }
        if (copies is null) return runs;
        context.ConsumeWork(runs.Count);
        return runs.Where((_, index) => !copies.Contains(index)).ToList().AsReadOnly();

        (List<int> Cell, int Position)? FindOriginal(PdfTextSpan run, string text, long cellX, long cellY) {
            double advance = Math.Abs(run.Advance), reach = Math.Min(CellSize, run.FontSize * 0.2D);
            for (long x = cellX - 1; x <= cellX + 1; x++) {
                for (long y = cellY - 1; y <= cellY + 1; y++) {
                    if (!cells.TryGetValue((text, x, y), out List<int>? cell)) continue;
                    context.ConsumeWork(cell.Count);
                    for (int position = 0; position < cell.Count; position++) {
                        PdfTextSpan other = runs[cell[position]];
                        double otherAdvance = Math.Abs(other.Advance), near = Math.Min(reach, Math.Min(advance, otherAdvance) * 0.5D);
                        if (Math.Abs(other.X - run.X) <= near && Math.Abs(other.Y - run.Y) <= near &&
                            Math.Abs(otherAdvance - advance) <= Math.Max(otherAdvance, advance) * 0.1D &&
                            Math.Abs(other.FontSize - run.FontSize) <= run.FontSize * 0.05D &&
                            Math.Abs(other.RotationDegrees - run.RotationDegrees) <= 1D) return (cell, position);
                    }
                }
            }
            return null;
        }

        static int Rank(PdfTextSpan run) => (run.IsArtifactContent ? 0 : run.MarkedContentId.HasValue ? 4 : 2) + (run.IsVisible ? 1 : 0);
        static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
    }
}
