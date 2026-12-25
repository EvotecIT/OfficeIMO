using AngleSharp.Dom;
using System.Globalization;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Returns whether a ::first-line style applies. lineWidth is the first line's length when it is
    // narrower than the block, as with text-wrap: balance; percentages still resolve against width.
    private bool ApplyFirstLineStyle(
        IElement? formattingContainer,
        double width,
        HtmlRenderBoxStyle parentStyle,
        List<HtmlInlineRun> targetRuns,
        double? lineWidth = null) {
        if (formattingContainer == null
            || !_styleResolver.TryResolvePseudo(
                formattingContainer,
                HtmlPseudoElementKind.FirstLine,
                width,
                parentStyle,
                out HtmlRenderBoxStyle firstLineStyle)) return false;

        IReadOnlyList<HtmlInlineRun> runs = PrepareArabicJoiningRuns(targetRuns);
        runs = PrepareConfiguredJoiningRuns(runs, parentStyle,
            run => CreateFirstLineRunStyle(run, firstLineStyle), reportLoss: false);
        width = Math.Max(0.01D, (lineWidth ?? width) - (parentStyle.TextIndent?.Resolve(width) ?? 0D));
        var styledRuns = new List<HtmlInlineRun>(runs.Count);
        PrepareInlineEdgeScopes(runs);
        InlineWordFitting wordFitting = CreateInlineWordFitting(
            runs,
            parentStyle,
            run => CreateFirstLineRunStyle(run, firstLineStyle));
        var previewLine = new InlineLine();
        bool firstLine = true;
        bool hasContent = false;
        double? widthBelowFirstLetter = null;
        for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
            HtmlInlineRun run = runs[runIndex];
            if (run.InlineEdgeBoundary != null) {
                if (firstLine) ProcessInlineEdgeBoundary(run, previewLine);
                styledRuns.Add(run);
                continue;
            }
            if (!firstLine || run.AtomicBlock != null || run.Text.Length == 0 || run.IsBidiBoundary) {
                styledRuns.Add(run);
                // A floated first letter takes its width from the first line.
                if (run.IsFirstLetter && run.FloatingBlock != null) {
                    widthBelowFirstLetter = width;
                    width = Math.Max(0.01D, width - run.FloatingBlock.Width);
                }
                if (firstLine && run.AtomicBlock != null) {
                    if (hasContent && previewLine.PreviewAdvance(run, run.AtomicBlock.Width) > width) firstLine = false;
                    else {
                        previewLine.Add(new InlineSegment(string.Empty, run.AtomicBlock.Width, run));
                        hasContent = true;
                    }
                }
                continue;
            }

            HtmlRenderBoxStyle runFirstLineStyle = CreateFirstLineRunStyle(run, firstLineStyle);
            IReadOnlyList<string> tokens = Tokenize(run.Text, run.Style.PreserveWhitespace, run.Style.BreakSpaces);
            int sourceOffset = 0;
            int logicalOffset = 0;
            for (int tokenIndex = 0; tokenIndex < tokens.Count; tokenIndex++) {
                string token = tokens[tokenIndex];
                string logicalToken = SliceLogicalToken(run, token, ref logicalOffset);
                if (token == "\n" && run.Style.PreserveWhitespace
                    && logicalOffset > 0 && logicalOffset < run.LogicalText.Length
                    && run.LogicalText[logicalOffset - 1] == '\r' && run.LogicalText[logicalOffset] == '\n') {
                    logicalOffset++;
                    logicalToken = "\n";
                }
                int sourceStartOffset = sourceOffset;
                sourceOffset += run.Style.PreserveWhitespace && token == "\n"
                    && run.Text[sourceOffset] == '\r'
                    && sourceOffset + 1 < run.Text.Length && run.Text[sourceOffset + 1] == '\n'
                        ? 2 : token.Length;
                run.InlineTokenEndsRun = tokenIndex == tokens.Count - 1;
                if (!firstLine) {
                    styledRuns.Add(run.CloneText(token, logicalToken, run.Style, run.IsFirstLetter));
                    continue;
                }
                if (token == "\u2028" || run.Style.PreserveWhitespace && (token == "\n" || token == "\r\n")) {
                    styledRuns.Add(run.CloneText(token, logicalToken, run.IsFirstLetter ? run.Style : runFirstLineStyle, run.IsFirstLetter));
                    firstLine = false;
                    continue;
                }

                HtmlRenderBoxStyle tokenStyle = run.IsFirstLetter ? run.Style : runFirstLineStyle;
                string measuredToken = !run.Style.PreserveWhitespace && IsWhitespaceToken(token) ? " " : token;
                double tokenWidth = tokenStyle.PreserveWhitespace && measuredToken.IndexOf('\t') >= 0
                    ? MeasureTabExpandedText(measuredToken, tokenStyle, previewLine.PreviewContentStart(run))
                    : MeasureInlineText(measuredToken, tokenStyle, run);
                bool followsFirstLetter = widthBelowFirstLetter.HasValue && !hasContent;
                if (followsFirstLetter && !run.Style.PreserveWhitespace && IsWhitespaceToken(token)) {
                    // A space after the floated letter opens the line, where it collapses.
                    styledRuns.Add(run.CloneText(token, logicalToken, tokenStyle));
                    continue;
                }
                double remainingWidth = Math.Max(0D, width - previewLine.PreviewAdvance(run, 0D, false));
                bool preventWrapping = parentStyle.PreventTextWrapping || run.Style.PreventTextWrapping;
                bool canBreakBefore = wordFitting.CanBreakBefore(run, sourceStartOffset);
                double previewAdvance = !preventWrapping
                    && (canBreakBefore || wordFitting.HasBreakInside(run, sourceStartOffset, sourceOffset)
                        || !IsWhitespaceToken(token)
                            && PrepareHyphenationToken(token, logicalToken, run.Style, reportUnsupportedLanguage: false).HasBreaks)
                        ? wordFitting.PreviewWithContinuation(previewLine, run, sourceOffset, tokenWidth)
                        : previewLine.PreviewAdvance(run, tokenWidth);
                bool moveWholeToken = !preventWrapping && hasContent && canBreakBefore && !IsWhitespaceToken(token)
                    && previewAdvance > width + 0.0001D
                    && (tokenStyle.HyphenateLimitZone > 0D && remainingWidth <= tokenStyle.HyphenateLimitZone + 0.0001D
                        || tokenStyle.HyphenateLimitLast == "always"
                            && !HasRemainingInlineFlowContent(runs, runIndex, tokens, tokenIndex)
                            && MeasureInlineText(measuredToken, run.Style, run) <= width + 0.0001D);
                if (moveWholeToken) {
                    firstLine = false;
                    styledRuns.Add(run.CloneText(token, logicalToken, run.Style, run.IsFirstLetter));
                    continue;
                }
                int split = -1;
                HyphenationToken? prepared = null;
                bool TrySplit() => !preventWrapping
                    && previewAdvance > width
                    && !IsWhitespaceToken(token)
                    && remainingWidth > 0.0001D
                    && TryResolveFirstLineTokenSplit(token, logicalToken, run.Style, tokenStyle, remainingWidth,
                        wordFitting.GetPrecedingCategory(run, sourceStartOffset), out split, out prepared);
                bool splits = TrySplit();
                if (!splits && followsFirstLetter && previewAdvance > width + 0.0001D
                    && (width <= 0.01D || !AllowsEmergencyTokenBreak(run.Style))) {
                    // As in float layout, the line starts below the letter, at full width, when there is no room beside it
                    // or the first word has no break that fits there.
                    remainingWidth += widthBelowFirstLetter!.Value - width;
                    width = widthBelowFirstLetter.Value;
                    splits = TrySplit();
                }
                if (splits) {
                    string prefix = token.Substring(0, split);
                    string suffix = token.Substring(split);
                    HtmlInlineRun prefixRun = run.CloneText(prefix, logicalToken.Substring(0, split), tokenStyle, run.IsFirstLetter);
                    prefixRun.EndsFirstLine = true;
                    prefixRun.FirstLineHyphen = prepared.HasValue ? run.Style.HyphenateCharacter : string.Empty;
                    prefixRun.PreparedHyphenation = prepared?.SliceSource(0, split);
                    styledRuns.Add(prefixRun);
                    if (suffix.Length > 0) {
                        HtmlInlineRun suffixRun = run.CloneText(suffix, logicalToken.Substring(split), run.Style, run.IsFirstLetter);
                        suffixRun.PreparedHyphenation = prepared?.SliceSource(split, token.Length - split);
                        styledRuns.Add(suffixRun);
                    }
                    firstLine = false;
                    hasContent = true;
                    continue;
                }
                if (!preventWrapping && hasContent && previewAdvance > width
                    && (IsWhitespaceToken(token) || canBreakBefore)) firstLine = false;
                HtmlRenderBoxStyle appliedStyle = firstLine ? tokenStyle : run.Style;
                styledRuns.Add(run.CloneText(token, logicalToken, appliedStyle, run.IsFirstLetter));
                if (firstLine) {
                    previewLine.Add(new InlineSegment(token, tokenWidth, run));
                    if (!IsWhitespaceToken(token)) hasContent = true;
                }
            }
        }
        targetRuns.Clear();
        targetRuns.AddRange(styledRuns);
        return true;
    }

    private static HtmlRenderBoxStyle CreateFirstLineRunStyle(HtmlInlineRun run, HtmlRenderBoxStyle firstLineStyle) {
        if (run.IsFirstLetter) return run.Style;
        HtmlRenderBoxStyle style = firstLineStyle.Clone();
        // Language comes from the originating element, not a CSS pseudo-element.
        style.Language = run.Style.Language;
        // ::first-line changes eligible font/paint properties. It must not
        // replace the originating run's whitespace and tab-stop contract.
        style.PreserveWhitespace = run.Style.PreserveWhitespace;
        style.BreakSpaces = run.Style.BreakSpaces;
        style.PreventTextWrapping = run.Style.PreventTextWrapping;
        style.TabSize = run.Style.TabSize;
        style.TabSizeIsLength = run.Style.TabSizeIsLength;
        // text-justify does not apply to ::first-line, so the run keeps its own.
        style.TextJustifyMode = run.Style.TextJustifyMode;
        style.TextJustifyNone = run.Style.TextJustifyNone;
        return style;
    }

    private bool TryResolveFirstLineTokenSplit(
        string token,
        string logicalToken,
        HtmlRenderBoxStyle layoutStyle,
        HtmlRenderBoxStyle firstLineStyle,
        double width,
        UnicodeCategory? precedingCategory,
        out int split,
        out HyphenationToken? prepared) {
        split = -1;
        prepared = null;
        ChargeLayoutOperations(token.Length, "first-line token search");
        string searchToken = GetFirstLineSearchToken(token, firstLineStyle, width);
        HyphenationToken hyphenation = PrepareHyphenationToken(token, logicalToken, layoutStyle);
        if (hyphenation.HasBreaks && firstLineStyle.HyphenateLimitLines != 0) {
            int FindBreak(IReadOnlyList<int> points) => FindLargestFittingFirstLineBreak(
                hyphenation.PaintText, points.Where(point => point > 0 && point < searchToken.Length
                    && point < hyphenation.SourceBoundaries.Count).ToArray(),
                layoutStyle.HyphenateCharacter, firstLineStyle, width);
            int point = FindBreak(hyphenation.PrimaryBreaks);
            if (point < 0) point = FindBreak(hyphenation.SecondaryBreaks);
            if (point > 0) split = hyphenation.SourceBoundaries[point];
            if (split > 0 && split < token.Length) {
                prepared = hyphenation;
                return true;
            }
        }

        IReadOnlyList<int> preferred = GetHtmlPreferredBreakPositions(
            searchToken,
            allowCjkBreaks: layoutStyle.WordBreak != "keep-all",
            precedingCategory);
        split = FindLargestFittingFirstLineBreak(searchToken, preferred, string.Empty, firstLineStyle, width);
        if (split > 0) return true;
        if (!AllowsEmergencyTokenBreak(layoutStyle)) return false;

        int[] graphemeStarts = StringInfo.ParseCombiningCharacters(searchToken);
        split = FindLargestFittingFirstLineBreak(searchToken, graphemeStarts, string.Empty, firstLineStyle, width);
        return split > 0 && split < token.Length;
    }

    private string GetFirstLineSearchToken(string token, HtmlRenderBoxStyle style, double width) {
        const int initialSearchCharacters = 16384;
        if (style.LetterSpacing < 0D) return token;
        if (token.Length <= initialSearchCharacters) return token;

        int target = initialSearchCharacters;
        var elements = StringInfo.GetTextElementEnumerator(token);
        while (elements.MoveNext()) {
            int boundary = elements.ElementIndex;
            if (boundary < target) continue;
            CheckCancellation();
            ChargeLayoutOperations((boundary + 31L) / 32L, "first-line token search");
            if (MeasureInlineText(token.Substring(0, boundary), style) > width + 0.0001D) {
                return token.Substring(0, boundary);
            }
            target = target > token.Length / 2 ? token.Length : target * 2;
        }
        return token;
    }

    private int FindLargestFittingFirstLineBreak(
        string text,
        IReadOnlyList<int> points,
        string suffix,
        HtmlRenderBoxStyle style,
        double width) {
        if (style.LetterSpacing < 0D) {
            for (int index = points.Count - 1; index >= 0; index--) {
                CheckCancellation();
                int point = points[index];
                if (point <= 0 || point >= text.Length) continue;
                ChargeLayoutOperations((long)point + suffix.Length, "first-line token splitting");
                if (MeasureInlineText(text.Substring(0, point) + suffix, style) <= width + 0.0001D) {
                    return point;
                }
            }
            return -1;
        }
        int low = 0;
        int high = points.Count - 1;
        int best = -1;
        while (low <= high) {
            CheckCancellation();
            ChargeLayoutOperation("first-line token splitting");
            int middle = low + (high - low) / 2;
            int point = points[middle];
            if (point <= 0) {
                low = middle + 1;
                continue;
            }
            if (point >= text.Length) {
                high = middle - 1;
                continue;
            }
            ChargeLayoutOperations((point + 31L) / 32L, "first-line token splitting");
            string candidate = text.Substring(0, point) + suffix;
            if (MeasureInlineText(candidate, style) <= width + 0.0001D) {
                best = point;
                low = middle + 1;
            } else {
                high = middle - 1;
            }
        }
        return best;
    }


}
