namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static (System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> Lines, System.Collections.Generic.List<double> LineHeights) WrapRichRunsCoreWithFirstLineOrigin(System.Collections.Generic.IEnumerable<PdfTextRun> runs, double maxWidthPts, double fontSize, PdfStandardFont baseFont, double lineHeight, double? firstLineWidthPts, double? firstLineOriginOffsetPts, double tabStopWidth, PdfCreateOptions? options, System.Collections.Generic.IReadOnlyList<PdfTabStop>? tabStops = null, Func<int, double, double, double, (double Width, double Origin, double Gap)>? lineLayout = null, double? minimumLineHeight = null, PdfLineSpacing? lineSpacing = null, PdfTextWhitespaceMode? textWhitespaceMode = null, RichWrapPurpose purpose = RichWrapPurpose.Layout, double? inlineRuleWidth = null, double? firstLineInlineRuleWidth = null, PdfJustificationMode? wordJustificationMode = null, RichRowLayout? rowLayout = null, System.Threading.CancellationToken cancellationToken = default) {
        bool normalized = false;
        // A caller's shaping provider sees each measurement, so text that does not fit is never measured twice.
        if ((options?.TextShapingProviderSnapshot == null || ReferenceEquals(options.TextShapingProviderSnapshot, OfficeIMO.Drawing.OfficeManagedTextShapingProvider.Instance)) &&
            lineLayout == null && rowLayout == null && lineSpacing == null && wordJustificationMode == null &&
            (tabStops == null || tabStops.Count == 0) &&
            (textWhitespaceMode ?? options?.TextWhitespaceMode ?? PdfTextWhitespaceMode.Collapse) == PdfTextWhitespaceMode.Collapse &&
            runs is System.Collections.Generic.IReadOnlyList<PdfTextRun> { Count: 1 } single &&
            IsPlainWordRun(single[0]) &&
            (WrapsAtSpacesAndHyphens(single[0], maxWidthPts, firstLineWidthPts, options) || CanFitOneLine(single[0], firstLineWidthPts ?? maxWidthPts, fontSize))) {
            cancellationToken.ThrowIfCancellationRequested();
            System.Collections.Generic.IReadOnlyList<PdfTextRun> effectiveRuns = NormalizeFallbackRuns(runs, baseFont, options);
            if (TryWrapPlainRun(effectiveRuns, maxWidthPts, fontSize, baseFont, lineHeight, firstLineWidthPts,
                    options, minimumLineHeight, out var wrapped, cancellationToken)) {
                return wrapped;
            }
            runs = effectiveRuns;
            normalized = true;
        }
        return WrapRichRunsGeneral(runs, maxWidthPts, fontSize, baseFont, lineHeight, firstLineWidthPts, firstLineOriginOffsetPts,
            tabStopWidth, options, tabStops, lineLayout, minimumLineHeight, lineSpacing, textWhitespaceMode, purpose,
            inlineRuleWidth, firstLineInlineRuleWidth, wordJustificationMode, rowLayout, normalized, cancellationToken);
    }

    // Text that cannot fit even in very narrow glyphs goes straight to the wrapper.
    private static bool CanFitOneLine(PdfTextRun run, double width, double fontSize) =>
        run.Text!.Length * (run.FontSize?.ToPoints() ?? fontSize) * 0.2D <= width;

    // Hyphenation, the run's own line-break rules and the marks on its first and last piece need the general wrapper once a line ends.
    private static bool WrapsAtSpacesAndHyphens(PdfTextRun run, double maxWidthPts, double? firstLineWidthPts, PdfCreateOptions? options) =>
        (firstLineWidthPts == null || firstLineWidthPts == maxWidthPts) && options?.TextHyphenationCallbackSnapshot == null &&
        run.Hyphenation == null && run.LineBreakRules is null or { OnlyDashes: true } && run.Embedding == null && !run.IsLabel && run.LayoutAnchor == null &&
        run.Text!.IndexOf(PdfTextLineBreakRules.OptionalHyphen) < 0;

    // Plain words separated by single spaces.
    private static bool IsPlainWordRun(PdfTextRun run) {
        string? text = run.Text;
        if (run.InlineElement != null || run.IsLineBoxStrut || run.FootnoteReference != null ||
            string.IsNullOrEmpty(text) || text![0] == ' ' || text[text.Length - 1] == ' ') return false;
        for (int index = 0; index < text.Length; index++) {
            char ch = text[index];
            if (ch is '\n' or '\r' or '\t' || ch == ' ' && text[index - 1] == ' ') return false;
        }
        return !run.FeatureSettings.TryGetValue("kern", out int kern) || kern <= 0;
    }

    /// <summary>
    /// Lays out one plain run whose words each fit a line, producing exactly the segments, heights and
    /// line placement the general wrapper produces for it, without its per-call wrapping state.
    /// Returns false, having measured only cached-equivalent text, when anything needs the general wrapper.
    /// </summary>
    private static bool TryWrapPlainRun(System.Collections.Generic.IReadOnlyList<PdfTextRun> effectiveRuns, double maxWidthPts,
        double fontSize, PdfStandardFont baseFont, double lineHeight, double? firstLineWidthPts, PdfCreateOptions? options,
        double? minimumLineHeight,
        out (System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>> Lines, System.Collections.Generic.List<double> LineHeights) result, System.Threading.CancellationToken cancellationToken) {
        result = default;
        if (effectiveRuns.Count != 1) return false;
        PdfTextRun run = effectiveRuns[0];
        if (!IsPlainWordRun(run)) return false;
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
        GetRichRunLineMetrics(font, namedFont, runFontSize, baseline, options, null, out double runAscent, out double runDescent, run.ScriptLineBox);
        if (!contributesDescent) runDescent = 0D;

        bool mayWrap = WrapsAtSpacesAndHyphens(run, maxWidthPts, firstLineWidthPts, options);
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
        var line = new RichLine(mayWrap && !CanFitOneLine(run, currentMaxWidth, fontSize) ? 0 : tokenCount);
        var lines = new System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>>(1) { line };
        double lineWidth = 0D;
        bool separated = false;
        int start = 0;
        while (start < text.Length) {
            int end = text.IndexOf(' ', start);
            if (end < 0) end = text.Length;
            string token = text.Substring(start, end - start);
            double tokenWidth = MeasureRichText(token, font, namedFont, runFontSize, baseline, options, featureSettings, horizontalTextScaling, characterSpacing);
            // A word that needs breaking inside a line of its own takes the general wrapper.
            if (!(tokenWidth > 0D) || tokenWidth > tokenCapacity) return false;
            if (separated && lineWidth + (spaceWidth + tokenWidth) > currentMaxWidth + RichTextWidthTolerance) {
                if (!mayWrap || lines.Count >= MaximumTextLayoutLines) return false;
                cancellationToken.ThrowIfCancellationRequested();
                if (token.Length > 1 && options?.SplitWordsAtLineEnd != false && !IsUnbreakableWord(token) &&
                    TrySplitPlainWord(token, currentMaxWidth + RichTextWidthTolerance - lineWidth - spaceWidth, options, run.LineBreakRules, font, namedFont,
                        runFontSize, baseline, featureSettings, horizontalTextScaling, characterSpacing, cancellationToken,
                        out string head, out double headWidth, out int consumed)) {
                    AddWord(head, headWidth);
                    token = token.Substring(consumed);
                    tokenWidth = MeasureRichText(token, font, namedFont, runFontSize, baseline, options, featureSettings, horizontalTextScaling, characterSpacing);
                    if (!(tokenWidth > 0D)) return false;
                    // The rest of the word follows no space.
                    separated = false;
                } else {
                    line[line.Count - 1].EndWithOwnTextSeparator();
                }
                line = new RichLine(line.Count);
                lines.Add(line);
                lineWidth = 0D;
            }
            AddWord(token, tokenWidth);
            separated = true;
            start = end + 1;
        }

        void AddWord(string word, double width) {
            bool spaced = separated && line.Count > 0;
            double leadingAdvance = spaced ? spaceWidth : 0D;
            line.Add(new RichSeg(word, bold, italic, underline, strike, color, run.BackgroundColor, run.LinkUri, run.LinkDestinationName, run.LinkContents,
                font, runFontSize, baseline, width, spaced, leadingAdvance, true, PdfTabLeaderStyle.None,
                namedFont: namedFont, underlineStyle: underlineStyle, strikethroughStyle: strikethroughStyle, decorationColor: run.DecorationColor,
                featureSettings: featureSettings, horizontalTextScaling: horizontalTextScaling, characterSpacing: characterSpacing,
                contributesLineBoxDescent: contributesDescent, formField: run.FormField, layoutAnchor: run.LayoutAnchor, sourceText: run.SourceText, baselineShift: run.BaselineShift, scriptLineBox: run.ScriptLineBox,
                footnoteReference: null, leadingTabStop: null,
                leadingUnderlineStyle: spaced ? runUnderlineStyle : OfficeIMO.OfficeTextDecorationStyle.None,
                leadingDecorationColor: separated ? runUnderlineColor : null,
                leadingDecorationFontSize: separated ? decorationFontSize : 0D,
                leadingDecorationTextRise: separated ? decorationTextRise : 0D,
                leadingStrikethroughStyle: separated && strike ? RunStrikethroughStyle(strikethroughStyle) : OfficeIMO.OfficeTextDecorationStyle.None,
                leadingIsTab: false, leadingTabAlignment: PdfTabAlignment.Left, leadingSpaceCount: separated ? 1 : 0,
                leadingIsOrdinarySpace: separated) { StartsRun = lines.Count == 1 && line.Count == 0, Effects = run.Effects }.WithSourceTabRun(null));
            lineWidth += width + leadingAdvance;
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

        var heights = new System.Collections.Generic.List<double>(lines.Count);
        foreach (System.Collections.Generic.List<RichSeg> wrapped in lines) {
            RefreshRichLinePlacementMetrics((RichLine)wrapped, baseFont, fontSize, options, null);
            heights.Add(height);
        }
        ((RichLine)lines[0]).IsFirstParagraphLine = true;
        line.IsLastParagraphLine = true;
        result = (lines, heights);
        return true;
    }

    // Letters and digits, with or without a mark after them, offer no place to end a line.
    private static bool IsUnbreakableWord(string word) {
        int length = word[word.Length - 1] is '.' or ',' or ';' or ':' or '!' or '?' or ')' ? word.Length - 1 : word.Length;
        for (int index = 0; index < length; index++) {
            if (word[index] is not (>= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9')) return false;
        }
        return true;
    }

    private static bool TrySplitPlainWord(string word, double available, PdfCreateOptions? options, PdfTextLineBreakRules? rules, PdfStandardFont font, PdfNamedFontFace? namedFont,
        double fontSize, OfficeTextBaseline baseline, OfficeIMO.Drawing.OfficeTextFeatureSettings featureSettings, double horizontalTextScaling, double characterSpacing,
        System.Threading.CancellationToken cancellationToken, out string head, out double headWidth, out int consumed) =>
        TrySplitTokenAtLineEnd(word, available, options, dashBreaksOnly: false,
            part => MeasureRichText(part, font, namedFont, fontSize, baseline, options, featureSettings, horizontalTextScaling, characterSpacing),
            out head, out headWidth, out consumed, out _, rules: rules, cancellationToken: cancellationToken);
}
