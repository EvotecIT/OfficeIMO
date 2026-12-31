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
        double? lineWidth = null,
        HtmlFloatExclusionHistory? inheritedFloats = null,
        InlineFloatContext? floatContext = null,
        PagedFloatBoundary? pageBoundary = null) {
        if (!TryCreateFirstLineStyles(formattingContainer, width, parentStyle, out FirstLineStyles firstLineStyles)) return false;

        IReadOnlyList<HtmlInlineRun> runs = PrepareArabicJoiningRuns(targetRuns);
        runs = PrepareConfiguredJoiningRuns(runs, parentStyle,
            run => CreateFirstLineRunStyle(run, firstLineStyles), reportLoss: false);
        // Floats beside the block and in the line shorten it. They are placed as layout places them, and taken back at the end.
        InlineFloatContext? floats = floatContext?.HasFloats == true || inheritedFloats?.Count > 0 || runs.Any(static run => run.FloatingBlock != null)
            ? floatContext ?? new InlineFloatContext(width, count => ChargeLayoutOperations(count, "inline float placement scans"), inheritedFloats) : null;
        (int, int) floatState = floats?.CapturePlacementState() ?? default;
        double lineTop = 0D;
        double textHeight = floats == null ? 0D : ResolveTextLineMetrics(string.Empty, parentStyle).Height;
        double widthLimit = lineWidth ?? width;
        double indent = parentStyle.TextIndent?.Resolve(width) ?? 0D;
        FitBesideFloats();
        var styledRuns = new List<HtmlInlineRun>(runs.Count);
        PrepareInlineEdgeScopes(runs);
        InlineWordFitting wordFitting = CreateInlineWordFitting(
            runs,
            parentStyle,
            // The rest of a word has the letter case and sizes of the first line too. It follows a letter.
            (run, text) => {
                HtmlRenderBoxStyle style = CreateFirstLineRunStyle(run, firstLineStyles);
                return CreateFirstLinePieces(run, text, text, style, "a", string.Empty).Sum(piece => MeasureInlineText(piece.Text, piece.Style, run));
            });
        var previewLine = new InlineLine();
        bool firstLine = true;
        bool hasContent = false;
        bool startsSecondLine = false;
        bool floatWaits = false;
        bool previousWasCollapsibleSpace = false;
        string previousText = string.Empty;
        for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
            HtmlInlineRun run = runs[runIndex];
            if (run.InlineEdgeBoundary != null) {
                if (firstLine) ProcessInlineEdgeBoundary(run, previewLine);
                styledRuns.Add(run);
                continue;
            }
            if (!firstLine || run.AtomicBlock != null || run.Text.Length == 0 || run.IsBidiBoundary) {
                styledRuns.Add(run);
                if (firstLine && run.FloatingBlock != null && !floatWaits) {
                    InlineFloatPlacement placement = floats!.Locate(run, hasContent ? lineTop : 0D);
                    if (pageBoundary is { } page && DefersFloat(run, placement.Y, page, out bool startsHere) && !startsHere) {
                        // It moves to the next page and takes no room here; later floats cannot stand above it.
                        floats.Reserve(floats.Locate(run, page.RemainingHeight));
                    // A float without room beside the text that is already there stands below this line.
                    } else if (hasContent && (placement.Y > lineTop + 0.0001D
                        || previewLine.Width + InlineFloatContext.OuterWidth(run) > width + 0.0001D)) floatWaits = true;
                    else {
                        floats.Reserve(placement);
                        FitBesideFloats();
                    }
                }
                if (firstLine && run.AtomicBlock != null) {
                    if (hasContent && previewLine.PreviewAdvance(run, run.AtomicBlock.Width) > width) firstLine = false;
                    else {
                        if (!hasContent) MoveBelowFloats(previewLine.PreviewAdvance(run, run.AtomicBlock.Width));
                        previewLine.Add(new InlineSegment(string.Empty, run.AtomicBlock.Width, run));
                        previousWasCollapsibleSpace = false;
                        hasContent = true;
                    }
                }
                continue;
            }

            HtmlRenderBoxStyle runFirstLineStyle = CreateFirstLineRunStyle(run, firstLineStyles);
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
                    AddSecondLineText(token, logicalToken);
                    continue;
                }
                if (token == "\u2028" || run.Style.PreserveWhitespace && (token == "\n" || token == "\r\n")) {
                    styledRuns.Add(run.CloneText(token, logicalToken, run.IsFirstLetter ? run.Style : runFirstLineStyle, run.IsFirstLetter));
                    firstLine = false;
                    continue;
                }

                HtmlRenderBoxStyle tokenStyle = run.IsFirstLetter ? run.Style : runFirstLineStyle;
                IReadOnlyList<HtmlInlineRun> pieces = CreateFirstLinePieces(run, token, logicalToken, tokenStyle, previousText,
                    tokenIndex + 1 < tokens.Count ? tokens[tokenIndex + 1] : TextAfterRun(runIndex));
                string styledToken = pieces.Count == 1 ? pieces[0].Text : string.Concat(pieces.Select(static piece => piece.Text));
                string measuredToken = !run.Style.PreserveWhitespace && IsWhitespaceToken(token) ? " " : styledToken;
                double tokenWidth = tokenStyle.PreserveWhitespace && measuredToken.IndexOf('\t') >= 0
                    ? MeasureTabExpandedText(measuredToken, tokenStyle, previewLine.PreviewContentStart(run))
                    : pieces.Count > 1 || !ReferenceEquals(pieces[0].Style, tokenStyle)
                        ? pieces.Sum(piece => MeasureInlineText(piece.Text, piece.Style, run))
                        : MeasureInlineText(measuredToken, tokenStyle, run);
                bool collapsibleSpace = !run.Style.PreserveWhitespace && IsWhitespaceToken(token);
                if (collapsibleSpace && (!hasContent || previousWasCollapsibleSpace)) {
                    // As in layout, a space collapses where the line starts and after another space.
                    styledRuns.Add(run.CloneText(token, logicalToken, tokenStyle));
                    continue;
                }
                previousWasCollapsibleSpace = collapsibleSpace;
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
                    startsSecondLine = true;
                    AddSecondLineText(token, logicalToken);
                    continue;
                }
                int split = -1;
                HyphenationToken? prepared = null;
                bool TrySplit() => !preventWrapping
                    && previewAdvance > width
                    && !IsWhitespaceToken(token)
                    && remainingWidth > 0.0001D
                    && styledToken.Length == token.Length
                    && TryResolveFirstLineTokenSplit(styledToken, logicalToken, run.Style, tokenStyle, pieces, remainingWidth,
                        wordFitting.GetPrecedingCategory(run, sourceStartOffset), out split, out prepared);
                bool splits = TrySplit();
                if (!splits && !hasContent && (width <= 0.01D || !AllowsEmergencyTokenBreak(run.Style)) && MoveBelowFloats(previewAdvance)) {
                    // As in float layout, the line starts below the floats when there is no room beside them
                    // or the first word has no break that fits there.
                    remainingWidth = Math.Max(0D, width - previewLine.PreviewAdvance(run, 0D, false));
                    splits = TrySplit();
                }
                if (splits) {
                    string suffix = token.Substring(split);
                    IReadOnlyList<HtmlInlineRun> prefixPieces = CreateFirstLinePieces(run, token.Substring(0, split),
                        logicalToken.Substring(0, split), tokenStyle, previousText, suffix);
                    for (int piece = 0; piece < prefixPieces.Count - 1; piece++) styledRuns.Add(prefixPieces[piece]);
                    HtmlInlineRun prefixRun = prefixPieces[prefixPieces.Count - 1];
                    prefixRun.EndsFirstLine = true;
                    prefixRun.FirstLineHyphen = prepared.HasValue ? run.Style.HyphenateCharacter : string.Empty;
                    if (prefixPieces.Count == 1) prefixRun.PreparedHyphenation = prepared?.SliceSource(0, split);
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
                    && (IsWhitespaceToken(token) || canBreakBefore)) {
                    firstLine = false;
                    startsSecondLine = true;
                    AddSecondLineText(token, logicalToken);
                    continue;
                }
                styledRuns.AddRange(pieces);
                previewLine.Add(new InlineSegment(token, tokenWidth, run));
                if (!IsWhitespaceToken(token)) hasContent = true;
                previousText = token;
            }

            void AddSecondLineText(string text, string logicalText) {
                HtmlInlineRun next = run.CloneText(text, logicalText, run.Style, run.IsFirstLetter);
                // The word can fit the first line in its own, smaller style, but it did not in the ::first-line style.
                if (startsSecondLine && !IsWhitespaceToken(text)) {
                    next.StartsSecondLine = true;
                    startsSecondLine = false;
                }
                styledRuns.Add(next);
            }
        }
        floats?.RestorePlacementState(floatState);
        targetRuns.Clear();
        targetRuns.AddRange(styledRuns);
        return true;

        void FitBesideFloats() {
            double available = floats == null ? widthLimit : Math.Min(widthLimit, floats.ResolveUsableBand(ref lineTop, textHeight).Width);
            width = Math.Max(0.01D, available - indent);
        }

        bool MoveBelowFloats(double needed) {
            bool moved = false;
            while (floats != null && needed > width + 0.0001D && floats.NextBottomAfter(lineTop) is double next && next > lineTop + 0.0001D) {
                lineTop = next;
                FitBesideFloats();
                moved = true;
            }
            return moved;
        }

        string TextAfterRun(int index) {
            while (++index < runs.Count && runs[index].AtomicBlock == null) {
                // The start of the next text is enough to tell whether a word goes on.
                if (runs[index].Text.Length > 0 && !runs[index].IsBidiBoundary)
                    return runs[index].Text.Substring(0, Math.Min(32, runs[index].Text.Length));
            }
            return string.Empty;
        }
    }

    /// <summary>
    /// The text of one token as ::first-line shows it. A text-transform or small capitals that only the first line
    /// has are applied here, because the block's own ones were applied before its lines were known.
    /// </summary>
    private IReadOnlyList<HtmlInlineRun> CreateFirstLinePieces(HtmlInlineRun run, string text, string logicalText,
        HtmlRenderBoxStyle style, string previousText, string followingText) {
        if (!run.IsFirstLetter && !IsWhitespaceToken(text)) {
            if (!string.Equals(style.TextTransform, run.Style.TextTransform, StringComparison.OrdinalIgnoreCase)
                && !string.Equals(style.TextTransform, "none", StringComparison.OrdinalIgnoreCase)
                // math-auto changes a letter only when it is the whole text, not one word of it.
                && (logicalText == run.LogicalText || !string.Equals(style.TextTransform, "math-auto", StringComparison.OrdinalIgnoreCase))) {
                // The text around it decides whether a letter starts or ends a word.
                text = logicalText = ApplyTextTransformSegments(new[] { previousText, text, followingText }, style, applySmallCaps: false)[1];
            }
            if (style.ApproximateSmallCaps && !run.Style.ApproximateSmallCaps) {
                HtmlInlineRun capitals = run.CloneText(text, logicalText, style);
                var pieces = new List<HtmlInlineRun> { capitals };
                ApplySmallCaps(pieces, new[] { capitals }, intrinsic: false);
                return pieces;
            }
        }
        return new[] { run.CloneText(text, logicalText, style, run.IsFirstLetter) };
    }

    private bool TryCreateFirstLineStyles(IElement? formattingContainer, double width, HtmlRenderBoxStyle parentStyle,
        out FirstLineStyles styles) {
        styles = null!;
        if (formattingContainer == null
            || !_styleResolver.TryResolvePseudo(formattingContainer, HtmlPseudoElementKind.FirstLine,
                width, parentStyle, out HtmlRenderBoxStyle firstLineStyle)) return false;
        styles = new FirstLineStyles(_styleResolver, formattingContainer, width, firstLineStyle);
        return true;
    }

    /// <summary>
    /// The styles of a block's text inside its ::first-line. Inline elements inherit from ::first-line there,
    /// so their own declarations, such as the italics of an em, still win over it.
    /// </summary>
    private sealed class FirstLineStyles {
        private readonly HtmlRenderStyleResolver _resolver;
        private readonly IElement _container;
        private readonly double _width;
        private readonly HtmlRenderBoxStyle _firstLineStyle;
        private readonly Dictionary<HtmlRenderStyleOrigin, HtmlRenderBoxStyle> _resolved =
            new Dictionary<HtmlRenderStyleOrigin, HtmlRenderBoxStyle>();

        internal FirstLineStyles(HtmlRenderStyleResolver resolver, IElement container, double width, HtmlRenderBoxStyle firstLineStyle) {
            _resolver = resolver;
            _container = container;
            _width = width;
            _firstLineStyle = firstLineStyle;
        }

        internal HtmlRenderBoxStyle Resolve(HtmlRenderBoxStyle style) {
            HtmlRenderBoxStyle resolved = ResolveDeclarations(style);
            return style.Origin == null ? resolved : style.Origin.Readjust(resolved);
        }

        private HtmlRenderBoxStyle ResolveDeclarations(HtmlRenderBoxStyle style) {
            var pending = new Stack<HtmlRenderStyleOrigin>();
            HtmlRenderBoxStyle? resolved = null;
            for (HtmlRenderStyleOrigin? origin = style.Origin; ; origin = origin.Parent?.Origin) {
                // Text from outside the block, or without declarations of its own, only takes the ::first-line style.
                if (origin == null) return _firstLineStyle;
                if (ReferenceEquals(origin.Element, _container) && origin.PseudoSemanticRole.Length == 0) break;
                if (_resolved.TryGetValue(origin, out resolved)) break;
                pending.Push(origin);
            }
            resolved ??= _firstLineStyle;
            while (pending.Count > 0) {
                HtmlRenderStyleOrigin origin = pending.Pop();
                resolved = _resolver.ResolveUnder(origin, _width, resolved);
                _resolved.Add(origin, resolved);
            }
            return resolved;
        }
    }

    private static HtmlRenderBoxStyle CreateFirstLineRunStyle(HtmlInlineRun run, FirstLineStyles firstLineStyles) {
        if (run.IsFirstLetter) return run.Style;
        HtmlRenderBoxStyle style = firstLineStyles.Resolve(run.Style).Clone();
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
        IReadOnlyList<HtmlInlineRun> pieces,
        double width,
        UnicodeCategory? precedingCategory,
        out int split,
        out HyphenationToken? prepared) {
        split = -1;
        prepared = null;
        ChargeLayoutOperations(token.Length, "first-line token search");
        // Small capitals mix two sizes in one word, so its parts are measured as they are painted.
        bool mixedSizes = pieces.Count > 1 || !ReferenceEquals(pieces[0].Style, firstLineStyle);
        double MeasurePrefix(string prefix, int sourceLength, string suffix) =>
            mixedSizes ? MeasureFirstLinePieces(pieces, sourceLength, suffix) : MeasureInlineText(prefix + suffix, firstLineStyle);
        string searchToken = GetFirstLineSearchToken(token, firstLineStyle, width);
        HyphenationToken hyphenation = PrepareHyphenationToken(token, logicalToken, layoutStyle);
        if (hyphenation.HasBreaks && firstLineStyle.HyphenateLimitLines != 0) {
            int FindBreak(IReadOnlyList<int> points) => FindLargestFittingFirstLineBreak(
                hyphenation.PaintText, points.Where(point => point > 0 && point < searchToken.Length
                    && point < hyphenation.SourceBoundaries.Count).ToArray(),
                layoutStyle.HyphenateCharacter, firstLineStyle, width,
                (prefix, suffix) => MeasurePrefix(prefix, hyphenation.SourceBoundaries[prefix.Length], suffix));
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
        split = FindLargestFittingFirstLineBreak(searchToken, preferred, string.Empty, firstLineStyle, width,
            (prefix, suffix) => MeasurePrefix(prefix, prefix.Length, suffix));
        if (split > 0) return true;
        if (!AllowsEmergencyTokenBreak(layoutStyle)) return false;

        int[] graphemeStarts = StringInfo.ParseCombiningCharacters(searchToken);
        split = FindLargestFittingFirstLineBreak(searchToken, graphemeStarts, string.Empty, firstLineStyle, width,
            (prefix, suffix) => MeasurePrefix(prefix, prefix.Length, suffix));
        return split > 0 && split < token.Length;
    }

    private double MeasureFirstLinePieces(IReadOnlyList<HtmlInlineRun> pieces, int length, string suffix) {
        double measured = 0D;
        for (int index = 0; index < pieces.Count; index++) {
            string text = pieces[index].Text;
            bool last = length <= text.Length || index == pieces.Count - 1;
            if (length < text.Length) text = text.Substring(0, length);
            length -= text.Length;
            measured += MeasureInlineText(text.Replace("\u00AD", string.Empty) + (last ? suffix : string.Empty), pieces[index].Style);
            if (last) break;
        }
        return measured;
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
        double width,
        Func<string, string, double> measure) {
        if (style.LetterSpacing < 0D) {
            for (int index = points.Count - 1; index >= 0; index--) {
                CheckCancellation();
                int point = points[index];
                if (point <= 0 || point >= text.Length) continue;
                ChargeLayoutOperations((long)point + suffix.Length, "first-line token splitting");
                if (measure(text.Substring(0, point), suffix) <= width + 0.0001D) {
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
            if (measure(text.Substring(0, point), suffix) <= width + 0.0001D) {
                best = point;
                low = middle + 1;
            } else {
                high = middle - 1;
            }
        }
        return best;
    }


}
