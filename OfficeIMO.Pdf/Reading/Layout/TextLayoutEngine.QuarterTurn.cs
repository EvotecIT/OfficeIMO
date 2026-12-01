namespace OfficeIMO.Pdf;

internal static partial class TextLayoutEngine {
    /// <summary>
    /// Orders lines for pages whose text mostly runs at a quarter turn (90°, 180° or 270°). Lines are then read
    /// top to bottom in the text's own frame rather than by page-space Y, which would read them in reverse or
    /// sideways. Pages with upright text, or no dominant direction, keep the page-space order.
    /// </summary>
    internal static List<TextLine> OrderByDominantQuarterTurn(List<TextLine> lines) {
        int angle = DominantQuarterTurn(lines, out double frameAngle);
        if (angle == 0) return lines;
        // Order in the text's actual frame, as the lines were grouped, so text a degree or two off the quarter turn
        // does not swap lines that sit far apart along the baseline.
        var coordinates = new PdfTextBaselineCoordinates(frameAngle, useLogicalLayoutBaseline: true);
        var normals = new double[lines.Count];
        var starts = new double[lines.Count];
        var order = new int[lines.Count];
        for (int index = 0; index < lines.Count; index++) {
            TextLine line = lines[index];
            double normal = 0D;
            double start = double.PositiveInfinity;
            foreach (PdfTextSpan span in line.Spans) {
                normal += coordinates.Normal(span);
                start = Math.Min(start, coordinates.Along(span));
            }
            normals[index] = line.Spans.Count == 0 ? 0D : normal / line.Spans.Count;
            starts[index] = line.Spans.Count == 0 ? 0D : start;
            order[index] = index;
        }
        Array.Sort(order, (left, right) => {
            int compare = normals[right].CompareTo(normals[left]);
            if (compare != 0) return compare;
            compare = starts[left].CompareTo(starts[right]);
            return compare != 0 ? compare : left.CompareTo(right);
        });
        var ordered = new List<TextLine>(lines.Count);
        foreach (int index in order) ordered.Add(lines[index]);
        return ordered;
    }

    /// <summary>Emits lines in the given order, one per line, keeping logical blank lines.</summary>
    internal static string EmitOrderedText(List<TextLine> lines) {
        var builder = new System.Text.StringBuilder();
        bool first = true;
        foreach (TextLine line in lines) AppendLine(builder, line, ref first);
        return builder.ToString();
    }

    // The quarter turn that carries at least 70% of the visible characters, or 0. The frame angle is the
    // character-weighted mean angle of the text within that quarter turn.
    private static int DominantQuarterTurn(List<TextLine> lines, out double frameAngle) {
        frameAngle = 0D;
        var weights = new long[4];
        var offsets = new double[4];
        long total = 0;
        foreach (TextLine line in lines) {
            foreach (PdfTextSpan span in line.Spans) {
                int weight = span.Text.Length;
                if (weight == 0) continue;
                total += weight;
                double angle = (span.RotationDegrees % 360D + 360D) % 360D;
                if (double.IsNaN(angle) || double.IsInfinity(angle)) continue;
                int quarter = (int)Math.Round(angle / 90D) % 4;
                double offset = angle - quarter * 90D;
                if (offset > 180D) offset -= 360D;
                if (Math.Abs(offset) <= 2D) {
                    weights[quarter] += weight;
                    offsets[quarter] += offset * weight;
                }
            }
        }
        if (total == 0) return 0;
        int dominant = 0;
        for (int quarter = 1; quarter < 4; quarter++) if (weights[quarter] > weights[dominant]) dominant = quarter;
        if (dominant == 0 || weights[dominant] < total * 0.7D) return 0;
        frameAngle = dominant * 90D + offsets[dominant] / weights[dominant];
        return dominant * 90;
    }
}
