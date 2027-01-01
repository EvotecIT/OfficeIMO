namespace OfficeIMO.Pdf;

internal static partial class TextLayoutEngine {
    /// <summary>
    /// Orders lines for pages whose text mostly runs at a quarter turn (90°, 180° or 270°). Lines are then read
    /// top to bottom in the text's own frame rather than by page-space Y, which would read them in reverse or
    /// sideways. Pages with upright text, or no dominant direction, keep the page-space order.
    /// </summary>
    internal static List<TextLine> OrderByDominantQuarterTurn(List<TextLine> lines) {
        if (!TryGetQuarterTurnFrame(lines, out PdfTextBaselineCoordinates frame)) return lines;
        List<TextLine> headings = TakeHeadingsOverVerticalWriting(ref lines, frame);
        _ = ProjectInFrameOrder(lines, frame, alongOrigin: 0D, out int[] order);
        foreach (int index in order) headings.Add(lines[index]);
        return headings;
    }

    // In the frame of its columns, a horizontal heading above vertical writing would be read after all of them.
    private static List<TextLine> TakeHeadingsOverVerticalWriting(ref List<TextLine> lines, PdfTextBaselineCoordinates frame) {
        var headings = new List<TextLine>();
        // Only text that runs down the page is vertical writing.
        if (frame.Along(0D, -1D) < 0.9D) return headings;
        int letters = 0, ideographs = 0;
        double start = double.PositiveInfinity;
        foreach (TextLine line in lines) {
            if (line.Spans.Count == 0 || Math.Abs(PdfAdvancedUnderstandingStages.NormalizeAngle(line.Spans[0].RotationDegrees + 90D)) > 2D) continue;
            foreach (PdfTextSpan span in line.Spans) start = Math.Min(start, frame.Along(span));
            foreach (char character in line.Text) {
                if (!char.IsLetter(character)) continue;
                letters++;
                if (PdfVerticalText.IsUprightCharacter(character)) ideographs++;
            }
        }
        if (letters == 0 || ideographs * 2 < letters) return headings;
        var others = new List<TextLine>(lines.Count);
        foreach (TextLine line in lines) {
            bool above = line.Spans.Count > 0 && Math.Abs(PdfAdvancedUnderstandingStages.NormalizeAngle(line.Spans[0].RotationDegrees)) <= 2D &&
                line.Spans.All(span => frame.Along(span) <= start);
            (above ? headings : others).Add(line);
        }
        if (headings.Count > 0) lines = others;
        return headings;
    }

    /// <summary>
    /// Emits a page whose text mostly runs at a quarter turn with the same column detection as upright text, done
    /// in the text's own frame: the page's extent along the baseline is the frame width and each line sits at its
    /// position across the baseline. Returns null for upright pages, which keep the page-space layout.
    /// </summary>
    internal static string? EmitQuarterTurnText(List<TextLine> lines, PdfPageBox pageBox, Options options,
        PdfTextLayoutOptions? layoutOptions) {
        if (!TryGetQuarterTurnFrame(lines, out PdfTextBaselineCoordinates frame)) return null;
        List<TextLine> headings = TakeHeadingsOverVerticalWriting(ref lines, frame);
        double first = frame.Along(pageBox.Left, pageBox.Bottom);
        double alongMin = first, alongMax = first;
        foreach (double along in new[] {
                     frame.Along(pageBox.Right, pageBox.Bottom),
                     frame.Along(pageBox.Left, pageBox.Top),
                     frame.Along(pageBox.Right, pageBox.Top) }) {
            alongMin = Math.Min(alongMin, along);
            alongMax = Math.Max(alongMax, along);
        }
        List<TextLine> projected = ProjectInFrameOrder(lines, frame, alongMin, out _);
        string text = EmitText(projected, DetectColumns(projected, alongMax - alongMin, options), layoutOptions);
        if (headings.Count == 0) return text;
        string heading = EmitOrderedText(headings);
        return (layoutOptions?.JoinSoftHyphensAcrossLines == true ? JoinHyphenation(heading) : heading) + "\n" + text;
    }

    // The frame of the dominant quarter turn, at the text's actual mean angle, so text a degree or two off the
    // quarter turn does not swap lines that sit far apart along the baseline.
    private static bool TryGetQuarterTurnFrame(List<TextLine> lines, out PdfTextBaselineCoordinates frame) {
        int angle = DominantQuarterTurn(lines, out double frameAngle);
        frame = new PdfTextBaselineCoordinates(frameAngle, useLogicalLayoutBaseline: true);
        return angle != 0;
    }

    // Copies of the lines in frame coordinates, in reading order. As for upright lines, Y is the baseline of the
    // line's first span, here measured across the frame's baseline; XStart and XEnd are the extent along it, from
    // alongOrigin. Text and logical line breaks are unchanged.
    private static List<TextLine> ProjectInFrameOrder(List<TextLine> lines, PdfTextBaselineCoordinates frame,
        double alongOrigin, out int[] order) {
        var projected = new TextLine[lines.Count];
        order = new int[lines.Count];
        for (int index = 0; index < lines.Count; index++) {
            TextLine line = lines[index];
            double normal = 0D;
            double start = double.PositiveInfinity;
            double end = double.NegativeInfinity;
            foreach (PdfTextSpan span in line.Spans) {
                double along = frame.Along(span);
                if (along < start) {
                    start = along;
                    normal = frame.Normal(span);
                }
                end = Math.Max(end, along + Math.Max(0D, span.LogicalLayoutAdvance));
            }
            bool empty = line.Spans.Count == 0;
            projected[index] = new TextLine(
                normal,
                empty ? 0D : start - alongOrigin,
                empty ? 0D : end - alongOrigin,
                line.Text,
                line.Spans as List<PdfTextSpan> ?? new List<PdfTextSpan>(line.Spans),
                line.ReadingDirection,
                line.BaselineNormal);
            order[index] = index;
        }
        Array.Sort(order, (left, right) => {
            int compare = projected[right].Y.CompareTo(projected[left].Y);
            if (compare != 0) return compare;
            compare = projected[left].XStart.CompareTo(projected[right].XStart);
            return compare != 0 ? compare : left.CompareTo(right);
        });
        var ordered = new List<TextLine>(lines.Count);
        foreach (int index in order) ordered.Add(projected[index]);
        return ordered;
    }

    /// <summary>
    /// Keeps the lines of text that is slanted or turned beside upright text together, in the order of their own frame.
    /// By their height on the page such lines would be read backwards or in no order. Returns the same list when there are none.
    /// </summary>
    internal static List<TextLine> OrderTurnedBlocks(List<TextLine> lines) {
        Dictionary<TextLine, List<TextLine>>? blocks = null;
        foreach ((double angle, List<TextLine> turned) in PdfAdvancedUnderstandingStages.GroupTurned(
                     lines.Where(static line => line.Spans.Count > 0), static line => line.Spans[0].RotationDegrees)) {
            if (turned.Count < 2) continue;
            List<TextLine> projected = ProjectInFrameOrder(turned, new PdfTextBaselineCoordinates(angle, useLogicalLayoutBaseline: true), alongOrigin: 0D, out int[] order);
            var found = new List<(List<TextLine> Lines, double Normal, double Start, double End)>();
            for (int index = 0; index < order.Length; index++) {
                TextLine line = projected[index];
                double reach = line.Spans.Max(static span => span.PageFontSize) * 3D;
                int block = found.FindIndex(other => other.Normal - line.Y <= reach && other.Start < line.XEnd && line.XStart < other.End);
                if (block < 0) found.Add((new List<TextLine> { turned[order[index]] }, line.Y, line.XStart, line.XEnd));
                else {
                    found[block].Lines.Add(turned[order[index]]);
                    found[block] = (found[block].Lines, line.Y, Math.Min(found[block].Start, line.XStart), Math.Max(found[block].End, line.XEnd));
                }
            }
            foreach (var block in found) {
                if (block.Lines.Count < 2) continue;
                foreach (TextLine line in block.Lines) (blocks ??= new Dictionary<TextLine, List<TextLine>>())[line] = block.Lines;
            }
        }
        if (blocks is null) return lines;
        var ordered = new List<TextLine>(lines.Count);
        var written = new HashSet<List<TextLine>>();
        foreach (TextLine line in lines) {
            if (!blocks.TryGetValue(line, out List<TextLine>? block)) ordered.Add(line);
            else if (written.Add(block)) ordered.AddRange(block);
        }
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
