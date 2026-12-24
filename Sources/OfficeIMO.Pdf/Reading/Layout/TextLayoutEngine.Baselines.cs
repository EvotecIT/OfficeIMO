namespace OfficeIMO.Pdf;

internal static partial class TextLayoutEngine {
    // The parser computes directions from transformed unit vectors, so independently
    // positioned fragments of one baseline can differ by floating-point roundoff.
    private static double RotationKey(PdfTextSpan span) =>
        OfficeRounding.Round((span.RotationDegrees % 360D + 360D) % 360D, 1) % 360D;

    private sealed class BaselineSpanGroup {
        internal readonly double Normal;
        internal readonly List<PdfTextSpan> Spans;
        internal List<PdfTextSpan>? OriginalSpans;

        internal BaselineSpanGroup(double normal, List<PdfTextSpan> spans) {
            Normal = normal;
            Spans = spans;
        }
    }

    private static List<TextLine> BuildBaselineLines(IReadOnlyList<PdfTextSpan> spans, Options options,
        Action<long>? consumeWork, Action? cancellationCheck) {
        var lines = new List<TextLine>();
        foreach (IReadOnlyList<PdfTextSpan> orientation in GroupByRotation(spans)) {
            cancellationCheck?.Invoke();
            var coordinates = new PdfTextBaselineCoordinates(orientation[0].RotationDegrees, useLogicalLayoutBaseline: true);
            IReadOnlyList<PdfTextSpan> ordered = OrderByBaselineThenAlong(orientation, coordinates);
            var groups = new List<BaselineSpanGroup>();
            // A baseline is the run of ordered spans from groupStart; each is copied out once it ends, at its size.
            int groupStart = 0;
            double currentNormal = coordinates.Normal(ordered[0]);
            double currentFont = ordered[0].FontSize;
            for (int index = 0; index < ordered.Count; index++) {
                cancellationCheck?.Invoke();
                PdfTextSpan span = ordered[index];
                double normal = coordinates.Normal(span);
                if (index == groupStart) { currentNormal = normal; continue; }
                double tolerance = Math.Max(0.5D, Math.Min(options.LineMergeMaxPoints,
                    Math.Min(currentFont, span.FontSize) * options.LineMergeToleranceEm));
                if (Math.Abs(normal - currentNormal) <= tolerance) {
                    int count = index - groupStart + 1;
                    currentFont = (currentFont * (count - 1) + span.FontSize) / count;
                } else {
                    groups.Add(new BaselineSpanGroup(currentNormal, CopyRange(ordered, groupStart, index)));
                    groupStart = index;
                    currentNormal = normal;
                    currentFont = span.FontSize;
                }
            }
            groups.Add(new BaselineSpanGroup(currentNormal, CopyRange(ordered, groupStart, ordered.Count)));
            AttachInlineScriptRuns(groups, coordinates, options, consumeWork, cancellationCheck);
            foreach (BaselineSpanGroup group in groups) {
                cancellationCheck?.Invoke();
                if (group.Spans.Count > 0) AddBuiltLines(lines, group.Spans, options, group.OriginalSpans);
            }
        }
        return lines;
    }

    private static List<PdfTextSpan> CopyRange(IReadOnlyList<PdfTextSpan> spans, int start, int end) {
        var range = new List<PdfTextSpan>(end - start);
        for (int index = start; index < end; index++) range.Add(spans[index]);
        return range;
    }

    // Same groups, in the same order, as GroupBy(RotationKey). Pages are almost always one orientation,
    // which needs no grouping copy.
    private static IEnumerable<IReadOnlyList<PdfTextSpan>> GroupByRotation(IReadOnlyList<PdfTextSpan> spans) {
        if (spans.Count == 0) return Array.Empty<IReadOnlyList<PdfTextSpan>>();
        double firstRotation = spans[0].RotationDegrees;
        double first = RotationKey(spans[0]);
        for (int index = 1; index < spans.Count; index++) {
            PdfTextSpan span = spans[index];
            if (!span.RotationDegrees.Equals(firstRotation) && !RotationKey(span).Equals(first)) {
                return spans.GroupBy(RotationKey).Select(static group => (IReadOnlyList<PdfTextSpan>)group.ToList());
            }
        }
        return new[] { spans };
    }

    // Stable order by descending baseline normal, then ascending position along it, as
    // OrderByDescending(Normal).ThenBy(Along) would produce, with each key computed once.
    private static IReadOnlyList<PdfTextSpan> OrderByBaselineThenAlong(IReadOnlyList<PdfTextSpan> spans, PdfTextBaselineCoordinates coordinates) {
        int count = spans.Count;
        if (count == 1) return spans;
        // Most pages paint in reading order and need neither the keys nor a copy.
        double previousNormal = coordinates.Normal(spans[0]);
        double previousAlong = coordinates.Along(spans[0]);
        int inOrder = 1;
        for (; inOrder < count; inOrder++) {
            double normal = coordinates.Normal(spans[inOrder]);
            double along = coordinates.Along(spans[inOrder]);
            if (ComparePosition(previousNormal, previousAlong, normal, along) > 0) break;
            previousNormal = normal;
            previousAlong = along;
        }
        if (inOrder == count) return spans;

        var normals = new double[count];
        var alongs = new double[count];
        for (int index = 0; index < count; index++) {
            normals[index] = coordinates.Normal(spans[index]);
            alongs[index] = coordinates.Along(spans[index]);
        }

        var order = new int[count];
        for (int index = 0; index < count; index++) order[index] = index;
        SortRuns(order, normals, alongs);
        var ordered = new List<PdfTextSpan>(count);
        for (int index = 0; index < count; index++) ordered.Add(spans[order[index]]);
        return ordered;
    }

    // Merges the stretches that are already in order. A page is painted in a few of them (header, body, footer), so
    // this needs little more than one comparison a span, and equal positions keep their paint order.
    private static void SortRuns(int[] order, double[] normals, double[] alongs) {
        int count = order.Length;
        int[] source = order;
        var target = new int[count];
        while (true) {
            int start = 0;
            while (start < count) {
                int middle = EndOfRun(source, start, normals, alongs);
                if (start == 0 && middle == count) {
                    if (!ReferenceEquals(source, order)) Array.Copy(source, order, count);
                    return;
                }
                int end = middle < count ? EndOfRun(source, middle, normals, alongs) : count;
                int left = start, right = middle;
                for (int index = start; index < end; index++) {
                    target[index] = right >= end || left < middle && Compare(source[left], source[right], normals, alongs) <= 0
                        ? source[left++]
                        : source[right++];
                }
                start = end;
            }
            (source, target) = (target, source);
        }
    }

    private static int EndOfRun(int[] order, int start, double[] normals, double[] alongs) {
        int end = start + 1;
        while (end < order.Length && Compare(order[end - 1], order[end], normals, alongs) <= 0) end++;
        return end;
    }

    private static int Compare(int left, int right, double[] normals, double[] alongs) =>
        ComparePosition(normals[left], alongs[left], normals[right], alongs[right]);

    private static int ComparePosition(double leftNormal, double leftAlong, double rightNormal, double rightAlong) {
        int normal = rightNormal.CompareTo(leftNormal);
        return normal == 0 ? leftAlong.CompareTo(rightAlong) : normal;
    }
}
