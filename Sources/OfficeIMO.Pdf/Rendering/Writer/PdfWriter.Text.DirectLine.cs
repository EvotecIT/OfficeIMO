using System.Text;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // Test hooks for the direct line rule: while set, this thread paints every line through the paragraph writer,
    // and the count shows how many lines the rule accepted.
    [ThreadStatic] internal static bool PaintLinesThroughParagraphWriter;
    [ThreadStatic] internal static int DirectlyPaintedLines;

    /// <summary>
    /// Whether a clipped paragraph is one line of plain text that <see cref="WriteClippedRichLineDirectly"/> paints
    /// exactly as <see cref="WriteClippedRichParagraph"/> would.
    /// </summary>
    /// <remarks>
    /// The rule: one untagged line, left to right, with no paint fragments, bar tabs or optional break marks, whose
    /// runs carry no inline objects, form fields, links, layout anchors, backgrounds, underlines, strikethrough,
    /// baseline shift, scaling or character spacing, trailing separators, tabs or tab leaders. Everything those
    /// features add to the paragraph writer is then known to write nothing, so the line skips it.
    /// </remarks>
    private static bool CanWriteRichLineDirectly(RichParagraphBlock block, List<List<RichSeg>> lines, int? markedContentId) {
        if (PaintLinesThroughParagraphWriter || markedContentId.HasValue || lines.Count != 1 || block.ExplicitBidiLevel.HasValue) return false;
        List<RichSeg> line = lines[0];
        if (line is RichLine { Fragments: not null } or RichLine { BarTabStops: not null }) return false;
        for (int index = 0; index < block.Runs.Count; index++) {
            // Optional break marks paint with a logical ActualText span (TryBeginOptionalBreakText).
            if (block.Runs[index].Text.IndexOf('\u200B') < 0) continue;
            return false;
        }
        for (int index = 0; index < line.Count; index++) {
            RichSeg segment = line[index];
            if (segment.InlineElement != null || segment.FormField != null || segment.LayoutAnchor != null ||
                segment.BackgroundColor.HasValue || segment.Underline || segment.Strike ||
                !string.IsNullOrEmpty(segment.Uri) || !string.IsNullOrEmpty(segment.DestinationName) ||
                segment.Baseline != PdfTextBaseline.Normal || segment.LineAlignmentRise != 0D ||
                HasRichTextSpacing(segment.HorizontalTextScaling, segment.CharacterSpacing) || segment.EndsWithTextSeparator) return false;
            if (segment.LeadingSpace && (segment.LeadingIsTab || segment.LeadingTabLeader != PdfTabLeaderStyle.None ||
                segment.LeadingUnderlineStyle != OfficeIMO.Drawing.OfficeTextDecorationStyle.None)) return false;
        }
        return ResolveRichParagraphBidiLevel(lines, 0, 1) == null;
    }

    /// <summary>
    /// Paints a line that <see cref="CanWriteRichLineDirectly"/> accepts: the paragraph writer's operators in the same
    /// order, through two builders the caller reuses for every such line.
    /// </summary>
    private static void WriteClippedRichLineDirectly(StringBuilder sb, ContentStreamBuilder clip, ContentStreamBuilder content,
        RichParagraphBlock block, List<RichSeg> line, PdfCreateOptions opts, double startY, double fontSize, double defaultLeading,
        double clipX, double clipY, double clipWidth, double clipHeight, double xOrigin, double widthUsed,
        IReadOnlyList<OfficeAlignment?>? lineAlignments, IReadOnlyList<double>? lineXOffsets, IReadOnlyList<double>? lineWidths,
        PdfStandardFont? baselineFont) {
        DirectlyPaintedLines++;
        clip.Reset(sb)
            .SaveState()
            .Rectangle(clipX, clipY, clipWidth, clipHeight)
            .ClipPath()
            .EndPath();

        OfficeAlignment lineAlign = ResolveRichLineAlignment(ResolveParagraphAlignment(block), lineAlignments, 0);
        double lineWidthUsed = ResolveRichLineWidth(widthUsed, null, lineWidths, 0);
        RichLineJustification plan = PlanRichLineJustification(line, lineAlign, block.Style ?? opts.DefaultParagraphStyleSnapshot,
            lineWidthUsed, true, opts);
        content.Reset(sb)
            .BeginText()
            .TextLeading(defaultLeading);

        double lineY = AdjustRichLineBaseline(startY, line, opts, fontSize, baselineFont);
        double lineXOrigin = ResolveRichLineXOrigin(xOrigin, null, lineXOffsets, 0);
        List<RichSeg> segs = plan.Segments;
        double wordSpacing = plan.WordSpacing;
        // Tw applies only to single-byte code 32. Composite-font lines are positioned explicitly.
        double pdfWordSpacing = wordSpacing != 0D && !AllUseSimpleFontText(segs, opts) ? 0D : wordSpacing;
        double dx = 0;
        if (lineAlign == OfficeAlignment.Center || plan.AlignCenter) dx = Math.Max(0, (lineWidthUsed - plan.Width) / 2);
        else if (lineAlign == OfficeAlignment.Right) dx = Math.Max(0, lineWidthUsed - plan.Width);
        else if (plan.AlignRight) dx = Math.Max(0, lineWidthUsed - plan.Width);
        content
            .TextMatrix(lineXOrigin + dx, lineY)
            .WordSpacing(pdfWordSpacing);

        double xCursor = dx;
        for (int si = 0; si < segs.Count; si++) {
            RichSeg s = segs[si];
            if (s.IsLineBoxStrut && s.Text.Length == 0 && s.LeadingAdvance == 0D) continue;
            string fontRes = GetFontResourceName(s.Font, s.NamedFont, ChooseNormal(opts.DefaultFont));
            double runFontSize = EffectiveRichFontSize(s.FontSize, s.Baseline);
            double textRise = TextRiseForBaseline(s.FontSize, s.Baseline) + s.LineAlignmentRise;
            content.Font(fontRes, runFontSize, opts.NeedsSyntheticOblique(s.Font, s.NamedFont), syntheticBold: opts.NeedsSyntheticBold(s.Font, s.NamedFont));
            content.FillColor((s.Color ?? block.DefaultColor ?? opts.DefaultTextColor) ?? global::OfficeIMO.OfficeColor.Black);

            if (s.LeadingSpace) {
                double gap = s.LeadingAdvance + (s.LeadingSpaceIsExpandable ? wordSpacing * s.LeadingSpaceCount : 0);
                if (!s.LeadingSpaceIsExpandable) {
                    content
                        .TextMatrix(lineXOrigin + xCursor, lineY)
                        .ShowText(EncodeTextShowCommand(" ", s.Font, s.NamedFont, opts, s.FeatureSettings, fontMetricScale: s.FontMetricScale), runFontSize, textRise, false);
                    xCursor += gap;
                    content.TextMatrix(lineXOrigin + xCursor, lineY);
                } else {
                    content.ShowText(EncodeTextShowCommand(" ", s.Font, s.NamedFont, opts, s.FeatureSettings, fontMetricScale: s.FontMetricScale), runFontSize, textRise, false);
                    xCursor += gap;
                    double paintedGap = MeasureRichText(" ", s.Font, s.NamedFont, s.FontSize, s.Baseline, opts, s.FeatureSettings);
                    if (Math.Abs(wordSpacing) > 0.0001 || Math.Abs(gap - paintedGap) > 0.0001)
                        content.TextMatrix(lineXOrigin + xCursor, lineY);
                }
            }

            PdfTextShowCommand textCommand = EncodeRichSegmentText(s, opts, null, null);
            if (opts.UseFontUnitTextLayout) content.TextMatrix(lineXOrigin + xCursor, lineY);
            content.ShowText(textCommand, runFontSize, textRise, false);
            xCursor += GetRichSegmentWidth(s);
        }
        content
            .WordSpacing(0)
            .EndText();
        clip.RestoreState();
    }
}
