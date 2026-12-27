using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>Source paragraph identity carried through cell line slicing and physical fragments.</summary>
    private readonly record struct RichLineJustificationPolicy(PdfJustificationMode Mode,
        bool ExplicitBreaks, bool LastLine, bool IsFinalParagraphLine, bool IsExplicitBreak,
        bool UseWordJustificationSpacing = false, bool RemainderRight = false) {
        internal RichLineJustificationPolicy(PdfParagraphStyle? style, bool final, bool explicitBreak)
            : this(style?.JustificationMode ?? PdfJustificationMode.Words,
                style?.JustifyExplicitLineBreaks == true, style?.JustifyLastLine == true, final, explicitBreak,
                style?.UseWordJustificationSpacing == true, style?.AlignJustifiedRemainderRight == true) { }
    }

    private readonly struct RichLineJustification {
        internal RichLineJustification(List<RichSeg> segments, double wordSpacing, double width, bool alignRight = false, bool alignCenter = false) {
            Segments = segments;
            WordSpacing = wordSpacing;
            Width = width;
            AlignRight = alignRight;
            AlignCenter = alignCenter;
        }
        internal List<RichSeg> Segments { get; }
        internal double WordSpacing { get; }
        internal double Width { get; }
        /// <summary>A justified line left at its natural width that sits at the right edge.</summary>
        internal bool AlignRight { get; }
        /// <summary>A distributed line with nothing to spread, which Word centres.</summary>
        internal bool AlignCenter { get; }
    }

    /// <summary>Plans one physical line's glyph and separator advances for paint and paint diagnostics.</summary>
    private static RichLineJustification PlanRichLineJustification(List<RichSeg> segments,
        OfficeAlignment alignment, PdfParagraphStyle? style, double availableWidth, bool isFinalParagraphLine, PdfCreateOptions options) {
        if (alignment != OfficeAlignment.Justify || !FollowsWordLines(style?.TextWhitespaceMode ?? options.TextWhitespaceMode, options))
            return PlanLineJustification(segments, alignment, style, availableWidth, isFinalParagraphLine, options);
        // The text before the wide spaces at the end reaches the edge of a stretched line. Other lines keep their decoration over them.
        double wrappedWidth = MeasureRichLineWidth(segments);
        HangEndingWideSpaces(segments, availableWidth, stretched: true, options);
        if (MeasureRichLineWidth(segments) == wrappedWidth)
            return PlanLineJustification(segments, alignment, style, availableWidth, isFinalParagraphLine, options);
        RichLineJustification plan = PlanLineJustification(segments, alignment, style, availableWidth, isFinalParagraphLine, options);
        if (plan.Width >= availableWidth - RichTextWidthTolerance) return plan;
        HangEndingWideSpaces(segments, availableWidth, stretched: false, options);
        return PlanLineJustification(segments, alignment, style, availableWidth, isFinalParagraphLine, options);
    }

    private static RichLineJustification PlanLineJustification(List<RichSeg> segments,
        OfficeAlignment alignment, PdfParagraphStyle? style, double availableWidth, bool isFinalParagraphLine, PdfCreateOptions options) {
        bool hangsWideSpaces = FollowsWordLines(style?.TextWhitespaceMode ?? options.TextWhitespaceMode, options);
        if (alignment != OfficeAlignment.Justify)
            // Only the older East Asian layouts let the mark of a line that is not justified stand out, and they fill the line up to it.
            return TryApplyWordCompressionPlan(segments, availableWidth, options, expands: alignment == OfficeAlignment.Left && !isFinalParagraphLine, hangsWideSpaces, out RichLineJustification narrowed) ? narrowed
                : new RichLineJustification(segments, 0D, MeasureRichLineWidth(segments));
        bool hardBreak = segments.Any(segment => segment.EndsWithHardBreak);
        RichLineJustificationPolicy? segmentPolicy = null;
        foreach (RichSeg segment in segments) {
            if (segment.JustificationPolicy.HasValue) { segmentPolicy = segment.JustificationPolicy; break; }
        }
        RichLineJustificationPolicy policy = segmentPolicy ?? new RichLineJustificationPolicy(style, isFinalParagraphLine, hardBreak);
        bool fills = policy.IsExplicitBreak ? policy.ExplicitBreaks : !policy.IsFinalParagraphLine || policy.LastLine;
        if (TryApplyWordCompressionPlan(segments, availableWidth, options, fills, hangsWideSpaces, out RichLineJustification compression))
            return compression;
        double naturalWidth = MeasureRichLineWidth(segments);
        bool expands = fills && availableWidth > naturalWidth;
        if (!expands) return new RichLineJustification(segments, 0D, naturalWidth, policy.RemainderRight);
        int lastTab = segments.FindLastIndex(segment => segment.LeadingIsTab);
        if (lastTab >= 0) {
            if (segments[lastTab].LeadingTabAlignment != PdfTabAlignment.Left)
                return new RichLineJustification(segments, 0D, naturalWidth);
            if (policy.UseWordJustificationSpacing && policy.Mode == PdfJustificationMode.Words)
                return StretchesEastAsianText(segments, lastTab, options)
                    ? PlanRichCharacterDistribution(segments, naturalWidth, availableWidth, options, true, FirstExpandableIndex(segments, lastTab) - 1, eastAsian: true, hangsWideSpaces)
                    : PlanRichWordSpaceDistribution(segments, naturalWidth, availableWidth, FirstExpandableIndex(segments, lastTab), policy.RemainderRight);
            return PlanRichAnchoredWordDistribution(segments, lastTab, naturalWidth, availableWidth, policy.RemainderRight);
        }
        if (policy.Mode != PdfJustificationMode.Characters) {
            if (policy.UseWordJustificationSpacing)
                return StretchesEastAsianText(segments, 0, options)
                    ? PlanRichCharacterDistribution(segments, naturalWidth, availableWidth, options, true, FirstExpandableIndex(segments, 0) - 1, eastAsian: true, hangsWideSpaces)
                    : PlanRichWordSpaceDistribution(segments, naturalWidth, availableWidth, FirstExpandableIndex(segments, 0), policy.RemainderRight);
            int gaps = segments.Where(segment => segment.LeadingSpace && segment.LeadingSpaceIsExpandable)
                .Sum(segment => segment.LeadingSpaceCount);
            return gaps > 0 ? new RichLineJustification(segments, (availableWidth - naturalWidth) / gaps, availableWidth)
                : new RichLineJustification(segments, 0D, naturalWidth, policy.RemainderRight);
        }
        return PlanRichCharacterDistribution(segments, naturalWidth, availableWidth, options, policy.UseWordJustificationSpacing, hangsWideSpaces: hangsWideSpaces);
    }

    /// <summary>Word stretches a justified line of East Asian text between its characters, not only at its spaces.</summary>
    private static bool StretchesEastAsianText(List<RichSeg> segments, int start, PdfCreateOptions options) {
        if (!options.BreaksBetweenIdeographs) return false;
        for (int index = start; index < segments.Count; index++)
            if (segments[index].InlineElement == null && segments[index].Text.Any(IsEastAsianText)) return true;
        return false;
    }

    /// <summary>Spaces before the first word of a line, or after its last tab, keep their width.</summary>
    private static int FirstExpandableIndex(List<RichSeg> segments, int start) =>
        segments.FindIndex(start, segment => segment.Text.Length > 0 || segment.InlineElement != null) is >= 0 and var first ? first + 1 : segments.Count;

    /// <summary>Consumes source-space preferred expansion before sharing the remaining width per ordinary space.</summary>
    private static RichLineJustification PlanRichWordSpaceDistribution(List<RichSeg> segments,
        double naturalWidth, double availableWidth, int startIndex = 0, bool alignRight = false) {
        int spaces = segments.Skip(startIndex).Where(Stretches).Sum(segment => segment.LeadingSpaceCount);
        if (spaces == 0) return new RichLineJustification(segments, 0D, naturalWidth, alignRight);
        double adjustment = availableWidth - naturalWidth;
        var resources = new List<OfficeTextSpacingResource>();
        for (int index = startIndex; index < segments.Count; index++) {
            RichSeg segment = segments[index];
            if (!Stretches(segment)) continue;
            // Preferred capacity follows the actual source-space metrics. The later
            // tier needs only the finite remaining request, shared per source space;
            // it does not introduce a font-specific or native-unit ceiling. A wide space takes part in that tier only.
            if (IsWordExpansionSpace(segment)) resources.Add(new OfficeTextSpacingResource(index, 0, 0D, WordPreferredExpansionCapacity(segment)));
            resources.Add(new OfficeTextSpacingResource(index, 4, 0D, adjustment * (segment.LeadingSpaceCount / (double)spaces)));
        }
        OfficeTextSpacingAllocation allocation = OfficeTextSpacingAllocator.Allocate(segments.Count, resources, adjustment);
        var distributed = new List<RichSeg>(segments.Count);
        for (int index = 0; index < segments.Count; index++) {
            RichSeg segment = segments[index];
            double delta = allocation.Deltas[index];
            distributed.Add(delta == 0D ? segment : segment.WithJustification(0D, segment.LeadingAdvance + delta, null));
        }
        return new RichLineJustification(distributed, 0D, naturalWidth + allocation.AppliedAdjustment);

        static bool Stretches(RichSeg segment) => IsWordExpansionSpace(segment) || IsWideCharacterSpace(segment);
    }

    private static bool IsWordExpansionSpace(RichSeg segment) => segment.LeadingSpace &&
        segment.LeadingIsOrdinarySpace && !segment.LeadingIsTab && segment.LeadingSpaceIsExpandable && segment.LeadingSpaceCount > 0 &&
        !Permits(segment, PdfPunctuationFit.WideSpaces);

    /// <summary>A space as wide as half of an East Asian character stretches like the characters.</summary>
    private static bool IsWideCharacterSpace(RichSeg segment) => segment.LeadingSpace && !segment.LeadingIsTab && Permits(segment, PdfPunctuationFit.WideSpaces);

    /// <summary>The source-space preferred tier shared by positive paint and whole-word break selection.</summary>
    private static double WordPreferredExpansionCapacity(RichSeg segment) =>
        IsWordExpansionSpace(segment) ? Math.Max(0D, segment.LeadingAdvance / 2D)
            // What a character of the average width takes on, as in GetWordPreferredCharacterCapacity.
            : IsWideCharacterSpace(segment) ? segment.LeadingAdvance / 32D : 0D;

    private static RichLineJustification PlanRichAnchoredWordDistribution(List<RichSeg> segments,
        int lastTab, double naturalWidth, double availableWidth, bool alignRight = false) {
        int gaps = 0;
        for (int index = lastTab + 1; index < segments.Count; index++)
            if (segments[index].LeadingSpace && segments[index].LeadingSpaceIsExpandable)
                gaps += segments[index].LeadingSpaceCount;
        if (gaps == 0) return new RichLineJustification(segments, 0D, naturalWidth, alignRight);
        double spacing = (availableWidth - naturalWidth) / gaps;
        var distributed = new List<RichSeg>(segments.Count);
        for (int index = 0; index < segments.Count; index++) {
            RichSeg segment = segments[index];
            // A left tab fixes the following field's start. Both policies retain all earlier
            // advances and expand only word separators within the final left-tab field.
            bool expands = index > lastTab && segment.LeadingSpace && segment.LeadingSpaceIsExpandable;
            distributed.Add(expands ? segment.WithJustification(0D,
                segment.LeadingAdvance + segment.LeadingSpaceCount * spacing, null) : segment);
        }
        return new RichLineJustification(distributed, 0D, availableWidth);
    }

    /// <summary>Maps logical ownership back to the encoded visual order, including RTL glyphs.</summary>
    private static int[] ResolveRichGlyphClusterStarts(IReadOnlyList<PdfGlyphInfo> glyphs) {
        int[] order = Enumerable.Range(0, glyphs.Count)
            .OrderBy(index => glyphs[index].LogicalClusterStart).ThenBy(index => glyphs[index].TextIndex).ToArray();
        PdfGlyphInfo[] logical = order.Select(index => glyphs[index]).ToArray();
        var starts = new int[glyphs.Count];
        for (int start = 0; start < logical.Length;) {
            int end = PdfGlyphClusters.End(logical, start, logical.Length);
            int sourceIndex = logical[start].LogicalClusterStart;
            for (int index = start; index < end; index++) starts[order[index]] = sourceIndex;
            start = end;
        }
        return starts;
    }
}
