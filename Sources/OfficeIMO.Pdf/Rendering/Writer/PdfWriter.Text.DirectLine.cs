using System.Text;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // Test hooks for the direct line rule: while set, this thread paints every line through the paragraph writer,
    // and the count shows how many lines the rule accepted.
    [ThreadStatic] internal static bool PaintLinesThroughParagraphWriter;
    [ThreadStatic] internal static int DirectlyPaintedLines;

    /// <summary>
    /// Whether a clipped paragraph is plain text that <see cref="WriteClippedRichLinesDirectly"/> paints exactly as
    /// <see cref="WriteClippedRichParagraph"/> would.
    /// </summary>
    /// <remarks>
    /// The rule: untagged, left-to-right lines with no paint fragments, bar tabs or optional break marks, whose runs
    /// carry no inline objects, form fields, links, layout anchors, backgrounds, underlines, strikethrough, baseline
    /// shift, scaling or character spacing, tabs or tab leaders. Everything those features add to the paragraph writer
    /// is then known to write nothing, so the lines skip it. Wrapped lines keep their line-end word space.
    /// </remarks>
    private static bool CanWriteRichLinesDirectly(RichParagraphBlock block, List<List<RichSeg>> lines, int? markedContentId) {
        if (PaintLinesThroughParagraphWriter || markedContentId.HasValue || lines.Count == 0 || block.ExplicitBidiLevel.HasValue) return false;
        for (int index = 0; index < block.Runs.Count; index++) {
            // Optional break marks paint with a logical ActualText span (TryBeginOptionalBreakText).
            if (block.Runs[index].Text.IndexOf('\u200B') < 0) continue;
            return false;
        }
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            List<RichSeg> line = lines[lineIndex];
            if (line is RichLine { Fragments: not null } or RichLine { BarTabStops: not null }) return false;
            for (int index = 0; index < line.Count; index++) {
                RichSeg segment = line[index];
                if (segment.InlineElement != null || segment.FormField != null || segment.LayoutAnchor != null ||
                    segment.BackgroundColor.HasValue || segment.Effects != null || segment.Underline || segment.Strike ||
                    !string.IsNullOrEmpty(segment.Uri) || !string.IsNullOrEmpty(segment.DestinationName) ||
                    segment.Baseline != OfficeTextBaseline.Normal || segment.LineAlignmentRise != 0D ||
                    HasRichTextSpacing(segment.HorizontalTextScaling, segment.CharacterSpacing)) return false;
                if (segment.LeadingSpace && (segment.LeadingIsTab || segment.LeadingTabLeader != PdfTabLeaderStyle.None ||
                    segment.LeadingUnderlineStyle != OfficeIMO.OfficeTextDecorationStyle.None ||
                    segment.LeadingStrikethroughStyle != OfficeIMO.OfficeTextDecorationStyle.None)) return false;
            }
        }
        return ResolveRichParagraphBidiLevel(lines, 0, lines.Count) == null;
    }

    /// <summary>
    /// Paints lines that <see cref="CanWriteRichLinesDirectly"/> accepts: the paragraph writer's operators in the same
    /// order, through two builders the caller reuses for every such paragraph.
    /// </summary>
    private static void WriteClippedRichLinesDirectly(StringBuilder sb, ContentStreamBuilder clip, ContentStreamBuilder content,
        RichParagraphBlock block, List<List<RichSeg>> lines, List<double> lineHeights, PdfCreateOptions opts, double startY,
        double fontSize, double defaultLeading, double clipX, double clipY, double clipWidth, double clipHeight,
        double xOrigin, double widthUsed, IReadOnlyList<OfficeAlignment?>? lineAlignments, IReadOnlyList<double>? lineXOffsets,
        IReadOnlyList<double>? lineWidths, PdfStandardFont? baselineFont) {
        DirectlyPaintedLines += lines.Count;
        clip.Reset(sb)
            .SaveState()
            .Rectangle(clipX, clipY, clipWidth, clipHeight)
            .ClipPath()
            .EndPath();
        content.Reset(sb)
            .BeginText()
            .TextLeading(defaultLeading);

        OfficeAlignment paragraphAlign = ResolveParagraphAlignment(block);
        PdfParagraphStyle? style = block.Style ?? opts.DefaultParagraphStyleSnapshot;
        double yOffset = 0D;
        for (int li = 0; li < lines.Count; li++) {
            List<RichSeg> line = lines[li];
            OfficeAlignment lineAlign = ResolveRichLineAlignment(paragraphAlign, lineAlignments, li);
            double lineWidthUsed = ResolveRichLineWidth(widthUsed, null, lineWidths, li);
            RichLineJustification plan = PlanRichLineJustification(line, lineAlign, style, lineWidthUsed, li == lines.Count - 1, opts);
            double lineY = AdjustRichLineBaseline(startY - yOffset, line, opts, fontSize, baselineFont);
            double lineXOrigin = ResolveRichLineXOrigin(xOrigin, null, lineXOffsets, li);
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
            double currentTextRise = 0;
            bool endsWithSeparator = false;
            for (int si = 0; si < segs.Count; si++) {
                RichSeg s = segs[si];
                endsWithSeparator |= s.EndsWithTextSeparator;
                if (s.IsLineBoxStrut && s.Text.Length == 0 && s.LeadingAdvance == 0D) continue;
                string fontRes = GetFontResourceName(s.Font, s.NamedFont, ChooseNormal(opts.DefaultFont));
                double runFontSize = EffectiveRichFontSize(s.FontSize, s.Baseline);
                double textRise = TextRiseForBaseline(s.FontSize, s.Baseline) + s.LineAlignmentRise;
                content.Font(fontRes, runFontSize, opts.NeedsSyntheticOblique(s.Font, s.NamedFont), syntheticBold: opts.NeedsSyntheticBold(s.Font, s.NamedFont));
                if (Math.Abs(textRise - currentTextRise) > 0.0001) {
                    content.TextRise(textRise);
                    currentTextRise = textRise;
                }
                content.FillColor((s.Color ?? block.DefaultColor ?? opts.DefaultTextColor) ?? global::OfficeIMO.OfficeColor.Black);

                if (s.LeadingSpace) {
                    double gap = s.LeadingAdvance + (s.LeadingSpaceIsExpandable ? wordSpacing * s.LeadingSpaceCount : 0);
                    if (!s.LeadingSpaceIsExpandable) {
                        content.TextMatrix(lineXOrigin + xCursor, lineY);
                        ShowWordSpace(content, s, opts, runFontSize, textRise);
                        xCursor += gap;
                        content.TextMatrix(lineXOrigin + xCursor, lineY);
                    } else {
                        ShowWordSpace(content, s, opts, runFontSize, textRise);
                        xCursor += gap;
                        double paintedGap = MeasureRichText(" ", s.Font, s.NamedFont, s.FontSize, s.Baseline, opts, s.FeatureSettings);
                        if (Math.Abs(wordSpacing) > 0.0001 || Math.Abs(gap - paintedGap) > 0.0001)
                            content.TextMatrix(lineXOrigin + xCursor, lineY);
                    }
                }

                if (s.KerningCommand != null || s.ReplacementText != null || s.PreservesPaintedGlyphs ||
                    !TryShowPlainText(content, s, s.Text, s.TextDirection, opts, runFontSize)) {
                    PdfTextShowCommand textCommand = EncodeRichSegmentText(s, opts, null, null).WithSourceText(s.ReplacementText);
                    if (opts.UseFontUnitTextLayout) content.TextMatrix(lineXOrigin + xCursor, lineY);
                    content.ShowText(textCommand, runFontSize, textRise, false);
                }
                xCursor += GetRichSegmentWidth(s);
            }

            if (endsWithSeparator) {
                // A wrapped line keeps the word space it broke at, in its run's formatting.
                RichSeg last = segs[segs.Count - 1];
                if (last.TextSeparatorStyle is { } separatorStyle) last = separatorStyle;
                double separatorFontSize = EffectiveRichFontSize(last.FontSize, last.Baseline);
                double separatorTextRise = TextRiseForBaseline(last.FontSize, last.Baseline) + last.LineAlignmentRise;
                content.Font(GetFontResourceName(last.Font, last.NamedFont, ChooseNormal(opts.DefaultFont)), separatorFontSize,
                    opts.NeedsSyntheticOblique(last.Font, last.NamedFont), syntheticBold: opts.NeedsSyntheticBold(last.Font, last.NamedFont));
                if (Math.Abs(separatorTextRise - currentTextRise) > 0.0001) {
                    content.TextRise(separatorTextRise);
                    currentTextRise = separatorTextRise;
                }
                ShowWordSpace(content, last, opts, separatorFontSize, separatorTextRise);
            }

            if (Math.Abs(currentTextRise) > 0.0001) {
                content.TextRise(0);
            }

            yOffset += li < lineHeights.Count ? lineHeights[li] : defaultLeading;
        }
        content
            .WordSpacing(0)
            .EndText();
        clip.RestoreState();
    }

    private static void ShowWordSpace(ContentStreamBuilder content, RichSeg segment, PdfCreateOptions options, double fontSize, double textRise) {
        if (TryShowPlainText(content, segment, " ", OfficeIMO.Drawing.OfficeTextDirection.Auto, options, fontSize)) return;
        content.ShowText(EncodeTextShowCommand(" ", segment.Font, segment.NamedFont, options, segment.FeatureSettings,
            fontMetricScale: segment.FontMetricScale), fontSize, textRise, false);
    }

    // Text from the font's plain-text tables is written without building the glyph run and command that describe it.
    private static bool TryShowPlainText(ContentStreamBuilder content, RichSeg segment, string text, OfficeIMO.Drawing.OfficeTextDirection direction,
        PdfCreateOptions options, double fontSize) =>
        direction is OfficeIMO.Drawing.OfficeTextDirection.Auto or OfficeIMO.Drawing.OfficeTextDirection.LeftToRight && UsesPlainText(options, segment.FeatureSettings) &&
        GetSegmentTrueTypeFont(segment, options) is { } font && content.TryShowPlainText(text, font, fontSize);

    private static PdfTrueTypeFontProgram? GetSegmentTrueTypeFont(RichSeg segment, PdfCreateOptions options) {
        PdfTrueTypeFontProgram? font;
        if (segment.NamedFont.HasValue) options.TryGetNamedFontProgram(segment.NamedFont.Value, out font);
        else options.TryGetEmbeddedStandardFontProgram(segment.Font, out font);
        return font;
    }
}
