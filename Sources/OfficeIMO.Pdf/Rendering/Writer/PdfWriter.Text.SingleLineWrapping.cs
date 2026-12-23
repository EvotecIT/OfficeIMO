namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static (System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> Lines, System.Collections.Generic.List<double> LineHeights) WrapRichRunsCoreWithFirstLineOrigin(System.Collections.Generic.IEnumerable<PdfTextRun> runs, double maxWidthPts, double fontSize, PdfStandardFont baseFont, double lineHeight, double? firstLineWidthPts, double? firstLineOriginOffsetPts, double tabStopWidth, PdfCreateOptions? options, System.Collections.Generic.IReadOnlyList<PdfTabStop>? tabStops = null, Func<int, double, double, double, (double Width, double Origin, double Gap)>? lineLayout = null, double? minimumLineHeight = null, PdfLineSpacing? lineSpacing = null, PdfTextWhitespaceMode? textWhitespaceMode = null, RichWrapPurpose purpose = RichWrapPurpose.Layout, double? inlineRuleWidth = null, double? firstLineInlineRuleWidth = null, PdfJustificationMode? wordJustificationMode = null, Func<int, double, double, double, RichTextRowFrame>? rowLayout = null, System.Threading.CancellationToken cancellationToken = default) {
        bool normalized = false;
        // A caller's shaping provider sees each measurement, so text that does not fit is never measured twice.
        if ((options?.TextShapingProviderSnapshot == null || ReferenceEquals(options.TextShapingProviderSnapshot, OfficeIMO.Drawing.OfficeManagedTextShapingProvider.Instance)) &&
            lineLayout == null && rowLayout == null && lineSpacing == null && wordJustificationMode == null &&
            (tabStops == null || tabStops.Count == 0) &&
            (textWhitespaceMode ?? options?.TextWhitespaceMode ?? PdfTextWhitespaceMode.Collapse) == PdfTextWhitespaceMode.Collapse &&
            runs is System.Collections.Generic.IReadOnlyList<PdfTextRun> { Count: 1 } single &&
            IsSingleLineCandidate(single[0], firstLineWidthPts ?? maxWidthPts, fontSize)) {
            cancellationToken.ThrowIfCancellationRequested();
            System.Collections.Generic.IReadOnlyList<PdfTextRun> effectiveRuns = NormalizeFallbackRuns(runs, baseFont, options);
            if (TryWrapSingleLineRun(effectiveRuns, maxWidthPts, fontSize, baseFont, lineHeight, firstLineWidthPts,
                    options, minimumLineHeight, out var wrapped)) {
                return wrapped;
            }
            runs = effectiveRuns;
            normalized = true;
        }
        return WrapRichRunsGeneral(runs, maxWidthPts, fontSize, baseFont, lineHeight, firstLineWidthPts, firstLineOriginOffsetPts,
            tabStopWidth, options, tabStops, lineLayout, minimumLineHeight, lineSpacing, textWhitespaceMode, purpose,
            inlineRuleWidth, firstLineInlineRuleWidth, wordJustificationMode, rowLayout, normalized, cancellationToken);
    }

    // Plain words separated by single spaces, short enough that one line can hold them.
    private static bool IsSingleLineCandidate(PdfTextRun run, double width, double fontSize) {
        string? text = run.Text;
        if (run.InlineElement != null || run.IsLineBoxStrut || run.FootnoteReference != null ||
            string.IsNullOrEmpty(text) || text![0] == ' ' || text[text.Length - 1] == ' ') return false;
        // Text that cannot fit even in very narrow glyphs goes straight to the wrapper.
        double size = (run.FontSize?.ToPoints()) ?? fontSize;
        if (text.Length * size * 0.2D > width) return false;
        for (int index = 0; index < text.Length; index++) {
            char ch = text[index];
            if (ch is '\n' or '\r' or '\t' || ch == ' ' && text[index - 1] == ' ') return false;
        }
        return !run.FeatureSettings.TryGetValue("kern", out int kern) || kern <= 0;
    }

    /// <summary>
    /// Lays out one plain run that fits on its first line, producing exactly the segments, height and
    /// line placement the general wrapper produces for it, without its per-call wrapping state.
    /// Returns false, having measured only cached-equivalent text, when anything needs the general wrapper.
    /// </summary>
    private static bool TryWrapSingleLineRun(System.Collections.Generic.IReadOnlyList<PdfTextRun> effectiveRuns, double maxWidthPts,
        double fontSize, PdfStandardFont baseFont, double lineHeight, double? firstLineWidthPts, PdfCreateOptions? options,
        double? minimumLineHeight,
        out (System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> Lines, System.Collections.Generic.List<double> LineHeights) result) {
        result = default;
        if (effectiveRuns.Count != 1) return false;
        PdfTextRun run = effectiveRuns[0];
        if (!IsSingleLineCandidate(run, double.MaxValue, fontSize)) return false;
        string text = run.Text!;

        bool bold = run.Bold, italic = run.Italic, underline = run.Underline, strike = run.Strikethrough;
        var underlineStyle = run.UnderlineStyle;
        var strikethroughStyle = run.StrikethroughStyle;
        var color = run.Color;
        var baseline = run.Baseline;
        var featureSettings = run.FeatureSettings;
        double horizontalTextScaling = run.HorizontalTextScaling;
        double characterSpacing = run.CharacterSpacing.ToPoints();
        var runUnderlineStyle = underline && underlineStyle != OfficeIMO.OfficeTextDecorationStyle.Words
            ? (underlineStyle == OfficeIMO.OfficeTextDecorationStyle.None ? OfficeIMO.OfficeTextDecorationStyle.Single : underlineStyle)
            : OfficeIMO.OfficeTextDecorationStyle.None;
        var runUnderlineColor = run.DecorationColor ?? color;
        double decorationFontSize = EffectiveRichFontSize((run.FontSize?.ToPoints()) ?? fontSize, baseline);
        double decorationTextRise = TextRiseForBaseline((run.FontSize?.ToPoints()) ?? fontSize, baseline) + run.BaselineShift;
        var runBaseFont = run.StandardFont.HasValue ? ChooseNormal(run.StandardFont.Value) : baseFont;
        var font = (bold && italic) ? ChooseBoldItalic(runBaseFont) : bold ? ChooseBold(runBaseFont) : italic ? ChooseItalic(runBaseFont) : runBaseFont;
        PdfNamedFontFace? namedFont = options != null &&
                                      options.TryResolveNamedFontFace(run.FontFamily, bold, italic, out PdfNamedFontFace resolvedNamedFont)
            ? resolvedNamedFont
            : null;
        double runFontSize = (run.FontSize?.ToPoints()) ?? fontSize;
        decorationTextRise += ResolveFontLineAlignmentRise(font, namedFont, decorationFontSize, options, null);
        bool contributesDescent = run.ContributesLineBoxDescent;
        GetRichRunLineMetrics(font, namedFont, runFontSize, baseline, options, null, out double runAscent, out double runDescent);
        if (!contributesDescent) runDescent = 0D;

        int tokenCount = 1;
        for (int index = 0; index < text.Length; index++) {
            if (text[index] == ' ') tokenCount++;
        }
        double spaceWidth = tokenCount > 1
            ? MeasureRichText(" ", font, namedFont, runFontSize, baseline, options, featureSettings, horizontalTextScaling, characterSpacing)
            : 0D;
        // The general wrapper drops a word's separator while the line's width is exactly zero, which only a space
        // that adds nothing or pulls the line back (negative character spacing) can bring about; such runs take it.
        if (tokenCount > 1 && !(spaceWidth > 0D)) return false;
        double currentMaxWidth = firstLineWidthPts ?? maxWidthPts;
        double tokenCapacity = Math.Min(currentMaxWidth, maxWidthPts) + RichTextWidthTolerance;
        var line = new RichLine(tokenCount);
        double lineWidth = 0D;
        int start = 0;
        while (start < text.Length) {
            int end = text.IndexOf(' ', start);
            if (end < 0) end = text.Length;
            string token = text.Substring(start, end - start);
            double tokenWidth = MeasureRichText(token, font, namedFont, runFontSize, baseline, options, featureSettings, horizontalTextScaling, characterSpacing);
            bool first = line.Count == 0;
            // A word that needs breaking or moving to another line takes the general wrapper.
            if (!(tokenWidth > 0D) || tokenWidth > tokenCapacity ||
                !first && lineWidth + (spaceWidth + tokenWidth) > currentMaxWidth + RichTextWidthTolerance) return false;
            double leadingAdvance = first ? 0D : spaceWidth;
            line.Add(new RichSeg(token, bold, italic, underline, strike, color, run.BackgroundColor, run.LinkUri, run.LinkDestinationName, run.LinkContents,
                font, runFontSize, baseline, tokenWidth, !first, leadingAdvance, true, PdfTabLeaderStyle.None,
                namedFont: namedFont, underlineStyle: underlineStyle, strikethroughStyle: strikethroughStyle, decorationColor: run.DecorationColor,
                featureSettings: featureSettings, horizontalTextScaling: horizontalTextScaling, characterSpacing: characterSpacing,
                contributesLineBoxDescent: contributesDescent, formField: run.FormField, layoutAnchor: run.LayoutAnchor, sourceText: run.SourceText, baselineShift: run.BaselineShift, scriptLineBoxSize: run.ScriptLineBoxSize,
                footnoteReference: null, leadingTabStop: null,
                leadingUnderlineStyle: first ? OfficeIMO.OfficeTextDecorationStyle.None : runUnderlineStyle,
                leadingDecorationColor: first ? null : runUnderlineColor,
                leadingDecorationFontSize: first ? 0D : decorationFontSize,
                leadingDecorationTextRise: first ? 0D : decorationTextRise,
                leadingStrikethroughStyle: first || !strike ? OfficeIMO.OfficeTextDecorationStyle.None : RunStrikethroughStyle(strikethroughStyle),
                leadingIsTab: false, leadingTabAlignment: PdfTabAlignment.Left, leadingSpaceCount: first ? 0 : 1,
                leadingIsOrdinarySpace: !first).WithSourceTabRun(null));
            lineWidth += tokenWidth + leadingAdvance;
            start = end + 1;
        }

        // The general wrapper's line height for this run: its leading-scaled advance, raised for a face
        // taller than the paragraph font.
        double lineHeightRatio = fontSize > 0 ? lineHeight / fontSize : 1.2D;
        double height = Math.Max(lineHeight, minimumLineHeight ?? 0);
        double runAdvance = contributesDescent ? runFontSize * lineHeightRatio : 0D;
        height = Math.Max(height, runAdvance);
        if (contributesDescent && runFontSize > 0D) {
            double baseFaceRatio = fontSize > 0D
                ? (GetAscenderForOptions(baseFont, fontSize, options) + GetDescenderForOptions(baseFont, fontSize, options)) / fontSize
                : 0D;
            double ink = runAscent + runDescent;
            double baseInk = baseFaceRatio * runFontSize;
            if (ink > runAdvance && ink > baseInk) height = Math.Max(height, ink + Math.Max(0D, runAdvance - baseInk));
        }

        RefreshRichLinePlacementMetrics(line, baseFont, fontSize, options, null);
        line.IsFirstParagraphLine = true;
        line.IsLastParagraphLine = true;
        result = (new System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>>(1) { line },
            new System.Collections.Generic.List<double>(1) { height });
        return true;
    }
}
