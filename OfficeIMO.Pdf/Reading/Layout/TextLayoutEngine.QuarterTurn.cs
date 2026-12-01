namespace OfficeIMO.Pdf;

internal static partial class TextLayoutEngine {
    /// <summary>
    /// Orders lines for pages whose text mostly runs at a quarter turn (90°, 180° or 270°). Lines are then read
    /// top to bottom in the text's own frame rather than by page-space Y, which would read them in reverse or
    /// sideways. Pages with upright text, or no dominant direction, keep the page-space order.
    /// </summary>
    internal static List<TextLine> OrderByDominantQuarterTurn(List<TextLine> lines) {
        int angle = DominantQuarterTurn(lines);
        if (angle == 0) return lines;
        var coordinates = new PdfTextBaselineCoordinates(angle, useLogicalLayoutBaseline: true);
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

    // The quarter turn that carries at least 70% of the visible characters, or 0.
    private static int DominantQuarterTurn(List<TextLine> lines) {
        var weights = new long[4];
        long total = 0;
        foreach (TextLine line in lines) {
            foreach (PdfTextSpan span in line.Spans) {
                int weight = span.Text.Length;
                if (weight == 0) continue;
                total += weight;
                double angle = (span.RotationDegrees % 360D + 360D) % 360D;
                if (double.IsNaN(angle) || double.IsInfinity(angle)) continue;
                int quarter = (int)Math.Round(angle / 90D) % 4;
                double distance = Math.Abs(angle - quarter * 90D);
                if (Math.Min(distance, 360D - distance) <= 2D) weights[quarter] += weight;
            }
        }
        if (total == 0) return 0;
        int dominant = 0;
        for (int quarter = 1; quarter < 4; quarter++) if (weights[quarter] > weights[dominant]) dominant = quarter;
        return dominant != 0 && weights[dominant] >= total * 0.7D ? dominant * 90 : 0;
    }
}
