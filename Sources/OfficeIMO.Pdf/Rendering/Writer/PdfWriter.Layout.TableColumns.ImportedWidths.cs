namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // Resolve actual run fonts and sizes, then measure break opportunities
    // explicitly: a wide layout never needs to discover internal breaks.
    private static TableCellTextLayout CreateImportedTableNoWrapLayout(TableCellLayout cell, PdfStandardFont font, double size,
        PdfCreateOptions? options, double runFontSizeScale = 1D, double minimumShrinkFontSize = 0D) =>
        CreateTableCellTextLayout(cell, TableCellNoWrapWidth, font, size, size * 1.25D, options, runFontSizeScale,
            minimumShrinkFontSize, purpose: RichWrapPurpose.IntrinsicMeasurement);

    private static double MeasureImportedTableTextWidth(TableCellLayout cell,
        PdfStandardFont font, double size, PdfCreateOptions? options, double runFontSizeScale = 1D, double minimumShrinkFontSize = 0D,
        bool wholeLine = false, bool objectsOnly = false, TableCellTextLayout? noWrapLayout = null,
        bool exactIndents = false, bool earlierLayoutIndents = false) {
        TableCellTextLayout layout = noWrapLayout ?? CreateImportedTableNoWrapLayout(cell, font, size, options,
            runFontSizeScale, minimumShrinkFontSize);
        double minimum = 0D;
        int paragraphIndex = 0;
        for (int lineIndex = 0; lineIndex < layout.Lines.Count; lineIndex++) {
            var line = layout.Lines[lineIndex];
            // An empty paragraph paints nothing, so a spacer column keeps its source width despite the paragraph's indent.
            if (MeasureRichLineWidth(line, options) <= 0D) continue;
            // An automatic table lets text hang into the cell margins, which makes it ask for less.
            double leastIndents = exactIndents ? double.MinValue : 0D;
            double indents = layout.LineWidths != null
                ? Math.Max(leastIndents, TableCellNoWrapWidth - layout.LineWidths[lineIndex]) : 0D;
            double firstLineIndents = indents;
            bool startsParagraph = false;
            PdfTableCellParagraph? paragraph = null;
            if (layout.ParagraphRanges is { Count: > 0 } ranges) {
                while (paragraphIndex + 1 < ranges.Count && ranges[paragraphIndex + 1].StartLine <= lineIndex)
                    paragraphIndex++;
                paragraph = ranges[paragraphIndex].Paragraph;
                startsParagraph = ranges[paragraphIndex].StartLine == lineIndex;
                if (earlierLayoutIndents) {
                    indents = GetEarlierLayoutIndents(paragraph);
                    firstLineIndents = indents + (startsParagraph ? GetEarlierLayoutMarkerTabGrowth(line, paragraph) : 0D);
                }
            }
            if (wholeLine || cell.NoWrap) {
                minimum = Math.Max(minimum, MeasureRichLineWidth(line, options) + firstLineIndents);
                continue;
            }
            if (paragraph != null && !earlierLayoutIndents) {
                // Only the opening word of a hanging paragraph is sure to have the first line's
                // extra room. Any later word may need the full body indent.
                double bodyIndents = paragraph.LeftIndent.ToPoints() + paragraph.RightIndent.ToPoints();
                indents = exactIndents ? bodyIndents : Math.Max(indents, Math.Max(0D, bodyIndents));
            }
            if (objectsOnly) {
                // A constrained source grid can wrap text below its word
                // preference, but paragraph indents and inline frames remain.
                minimum = Math.Max(minimum, indents);
                foreach (RichSeg segment in line)
                    if (segment.InlineElement != null)
                        minimum = Math.Max(minimum, GetRichSegmentWidth(segment) + indents);
                continue;
            }
            var word = new System.Collections.Generic.List<RichSeg>();
            double MeasureWord() {
                bool opensParagraph = startsParagraph && word.Count > 0;
                if (opensParagraph) startsParagraph = false;
                return MeasureImportedTableWordMinimumWithIndents(word, options, indents, firstLineIndents, opensParagraph);
            }
            foreach (RichSeg segment in line) {
                if (segment.InlineElement != null && segment.InlineElement is not PdfInlineBox { IsTextSpacer: true }) {
                    // Inline pictures can wrap independently of adjacent words;
                    // their own frame is the indivisible minimum, not the full
                    // text-and-picture sequence without spaces.
                    minimum = Math.Max(minimum, MeasureWord());
                    minimum = Math.Max(minimum, GetRichSegmentWidth(segment) + indents);
                    word.Clear();
                    continue;
                }
                if (segment.LeadingSpace || segment.LeadingIsTab) {
                    minimum = Math.Max(minimum, MeasureWord());
                    word.Clear();
                }
                word.Add(segment);
                if (segment.EndsWithHardBreak || segment.EndsWithTextSeparator) {
                    minimum = Math.Max(minimum, MeasureWord());
                    word.Clear();
                }
            }
            minimum = Math.Max(minimum, MeasureWord());
        }
        return minimum;
    }

    // Layouts before Word 2013 size a column as if every word stood at the hanging first line, and leave a positive
    // first-line indent out.
    private static double GetEarlierLayoutIndents(PdfTableCellParagraph paragraph) =>
        paragraph.LeftIndent.ToPoints() + paragraph.RightIndent.ToPoints() + Math.Min(0D, paragraph.FirstLineIndent.ToPoints());

    // They also make the tab after a list marker as wide as the whole left indent, measured from where the marker starts.
    private static double GetEarlierLayoutMarkerTabGrowth(System.Collections.Generic.IReadOnlyList<RichSeg> line, PdfTableCellParagraph paragraph) {
        double marker = 0D;
        foreach (RichSeg segment in line) {
            if (segment.LeadingSpace || segment.LeadingIsTab) return 0D;
            double width = GetRichSegmentWidth(segment);
            if (segment.InlineElement is PdfInlineBox { IsTextSpacer: true })
                return paragraph.LeftIndent.ToPoints() > marker ? paragraph.LeftIndent.ToPoints() - marker - width : 0D;
            marker += width;
        }
        return 0D;
    }

    private static double MeasureImportedTableWordMinimumWithIndents(System.Collections.Generic.IReadOnlyList<RichSeg> segments,
        PdfCreateOptions? options, double continuationIndents, double firstLineIndents, bool opensParagraph) {
        if (segments.Count == 0) return continuationIndents;
        string text = string.Concat(segments.Select(segment => segment.Text));
        if (text.Length == 0) return segments.Sum(GetRichSegmentWidth) +
            (segments.Any(segment => segment.InlineElement is PdfInlineBox { IsTextSpacer: true }) ? firstLineIndents : continuationIndents);
        // Word permits hyphen and multilingual breaks but keeps a slash token
        // whole when finding a table minimum. Generic technical-token wrapping
        // remains independent of this imported-grid policy.
        int[] hyphens = GetValidHyphenationBreakpoints(text, options)
            .Concat(Enumerable.Range(1, text.Length - 1).Where(index => text[index - 1] == PdfTextLineBreakRules.OptionalHyphen)).Distinct().OrderBy(point => point).ToArray();
        int[] points = MergeImportedTableWordBreakpoints(text, GetValidSoftLineBreakpoints(text, options), hyphens,
            OfficeIMO.Drawing.OfficeTextLineBreaks.GetBreakPositions(text));
        double minimum = 0D;
        int start = 0;
        int firstSegment = 0;
        int firstSegmentStart = 0;
        foreach (int end in points) {
            // Retain the first segment that can overlap this chunk. Advancing it
            // across chunks keeps many breakpoints and many runs linear.
            while (firstSegment < segments.Count) {
                RichSeg skipped = segments[firstSegment];
                int skippedEnd = firstSegmentStart + skipped.Text.Length;
                if (skippedEnd > start || skipped.Text.Length == 0 && firstSegmentStart >= start) break;
                firstSegmentStart = skippedEnd;
                firstSegment++;
            }
            int segmentStart = firstSegmentStart;
            double width = 0D;
            bool hasTextSpacer = false;
            RichSeg? lastSegment = null;
            for (int segmentIndex = firstSegment; segmentIndex < segments.Count && segmentStart < end; segmentIndex++) {
                RichSeg segment = segments[segmentIndex];
                int left = Math.Max(start, segmentStart);
                int right = Math.Min(end, segmentStart + segment.Text.Length);
                if (right > left) {
                    width += left == segmentStart && right == segmentStart + segment.Text.Length
                        ? GetRichSegmentWidth(segment)
                        : MeasureRichText(segment.Text.Substring(left - segmentStart, right - left),
                            segment.Font, segment.NamedFont, segment.FontSize, segment.Baseline, options, segment.FeatureSettings, segment.HorizontalTextScaling, segment.CharacterSpacing);
                    lastSegment = segment;
                } else if (segment.Text.Length == 0 && segmentStart >= start && segmentStart < end) {
                    width += GetRichSegmentWidth(segment);
                    hasTextSpacer |= segment.InlineElement is PdfInlineBox { IsTextSpacer: true };
                }
                segmentStart += segment.Text.Length;
            }
            if (end < text.Length && lastSegment != null && Array.BinarySearch(hyphens, end) >= 0)
                width += MeasureRichText("-", lastSegment.Font, lastSegment.NamedFont,
                    lastSegment.FontSize, lastSegment.Baseline, options, lastSegment.FeatureSettings, lastSegment.HorizontalTextScaling, lastSegment.CharacterSpacing);
            // Only the opening chunk or the one containing the marker spacer occupies the hanging
            // first-line frame. Later hyphen/CJK chunks need the full body indent.
            minimum = Math.Max(minimum, width + (hasTextSpacer || opensParagraph && start == 0 ? firstLineIndents : continuationIndents));
            start = end;
        }
        return minimum;
    }

    /// <summary>
    /// The distinct soft, hyphenation and line-break points in ascending order, then the text length. Line breaks after
    /// a solidus are left out, so a slash token stays whole.
    /// </summary>
    private static int[] MergeImportedTableWordBreakpoints(string text, int[] soft, int[] hyphens,
        System.Collections.Generic.IReadOnlyList<int> breaks) {
        var points = new int[soft.Length + hyphens.Length + breaks.Count + 1];
        int count = 0;
        foreach (int point in soft) points[count++] = point;
        foreach (int point in hyphens) points[count++] = point;
        for (int index = 0; index < breaks.Count; index++) {
            int point = breaks[index];
            if (text[point - 1] != '/') points[count++] = point;
        }
        Array.Sort(points, 0, count);
        int distinct = 0;
        for (int index = 0; index < count; index++) {
            if (distinct == 0 || points[distinct - 1] != points[index]) points[distinct++] = points[index];
        }
        points[distinct++] = text.Length;
        if (distinct == points.Length) return points;
        Array.Resize(ref points, distinct);
        return points;
    }

    private static double ResolveImportedTableCellWrapWidth(TableCellLayout cell, double innerWidth,
        PdfStandardFont font, double size, PdfCreateOptions? options, double runFontSizeScale,
        double minimumShrinkFontSize, bool wrapOversizedNoWrap) {
        bool noWrap = cell.NoWrap;
        // Word can enlarge an automatic grid for a no-wrap cell, but falls
        // back to wrapping when its text cannot fit inside the page frame.
        if (noWrap && wrapOversizedNoWrap &&
            MeasureImportedTableTextWidth(cell, font, size, options, runFontSizeScale, minimumShrinkFontSize) > innerWidth + .001D)
            noWrap = false;
        return GetTableCellWrapWidth(innerWidth, noWrap);
    }
}
