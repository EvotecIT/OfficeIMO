namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    internal sealed class QuoteParser : MarkdownSourceLinesBlockParser {
        public override bool TryParse(MarkdownSourceLines lines, ref int i, MarkdownLoadOptions options, MarkdownDocument doc, MarkdownReaderState state) {
            var t = lines[i];
            // Exclude callouts (handled earlier): they start with "> [!"
            if (CountLeadingIndentColumns(t) > 3) return false;
            var quoteMarkerIndex = GetFirstNonWhitespaceIndex(t);
            if (quoteMarkerIndex >= t.Length || t[quoteMarkerIndex] != '>') return false;
            var trimmed = quoteMarkerIndex == 0 ? t : t.Substring(quoteMarkerIndex);
            if (options.Callouts &&
                IsCalloutHeader(trimmed, options, out _, out _)) return false;

            // Collect contiguous quote lines and un-prefix one ">" level
            var inner = new System.Collections.Generic.List<string>();
            var innerSourceLines = new System.Collections.Generic.List<MarkdownSourceLineSlice>();
            var markerSourceSpans = state.CaptureSyntaxTree
                ? new System.Collections.Generic.List<MarkdownSourceSpan>()
                : null;
            int j = i;
            bool sawQuotedLine = false;
            var nestedQuoteEnd = (Line: -1, IsOpen: false);
            var literalBlock = new QuotedLiteralBlockState(state);
            while (j < lines.Length) {
                var ln = lines[j];
                var ltrim = ln.TrimStart();
                bool isIndentedPastMarker = CountLeadingIndentColumns(ln) > 3;
                if (ltrim.StartsWith(">", StringComparison.Ordinal) && !(isIndentedPastMarker && options.StrictListIndentation)) {
                    if (isIndentedPastMarker) break;

                    // Strip one level
                    var expanded = ExpandWhitespaceAfterContainerMarker(ln, ln.IndexOf('>') + 1);
                    var stripped = StripSingleQuoteMarker(expanded);

                    // Callout-like text inside quoted fenced code or an HTML block is literal; it does not split the quote.
                    if (!literalBlock.Continue(stripped)) {
                        if (sawQuotedLine
                            && options.Callouts
                            && inner.Count > 0
                            && IsCalloutHeader(ltrim, options, out _, out _)) {
                            break;
                        }

                        if (!literalBlock.TryOpenFence(stripped, options)) {
                            literalBlock.TryOpenTopLevelHtmlBlock(stripped, lines, j, options);
                        }
                    }

                    int contentStartColumn = GetQuoteContentStartColumn(expanded);
                    if (inner.Count == 0) {
                        int leadingColumns = CountLeadingIndentColumns(stripped);
                        stripped = NormalizeContainerContentIndent(stripped);
                        contentStartColumn += leadingColumns - CountLeadingIndentColumns(stripped);
                    }
                    if (inner.Count > 0 &&
                        TryNormalizeQuotedNestedQuoteContinuation(inner, stripped, options, ref nestedQuoteEnd, out var normalizedNestedQuoteLine)) {
                        stripped = normalizedNestedQuoteLine;
                    } else if (inner.Count > 0 &&
                        TryNormalizeQuotedListContinuationLine(inner[inner.Count - 1], stripped, options, out var normalizedQuotedLine)) {
                        stripped = normalizedQuotedLine;
                    } else if (inner.Count > 0 &&
                        TryNormalizeQuotedIndentedParagraphContinuation(inner[inner.Count - 1], stripped, options, out var normalizedQuotedParagraphLine)) {
                        stripped = normalizedQuotedParagraphLine;
                    }

                    inner.Add(stripped);
                    innerSourceLines.Add(new MarkdownSourceLineSlice(
                        stripped,
                        state.SourceLineOffset + j + 1,
                        contentStartColumn,
                        isLazyQuoteContinuation: state.LazyQuoteContinuationLines.Contains(j) && TryGetSetextHeadingUnderlineLevel(stripped, out _),
                        isQuoteContainerLine: true));
                    var markerSourceSpan = CreateQuoteMarkerSourceSpan(ln, state.SourceLineOffset + j + 1, state);
                    if (markerSourceSpan.HasValue && markerSourceSpans != null) {
                        markerSourceSpans.Add(markerSourceSpan.Value);
                    }
                    sawQuotedLine = true;
                    j++;
                    continue;
                }

                // Lazy continuation: allow a non-quoted line to continue a blockquote paragraph
                // until a blank line followed by a non-quoted line ends the blockquote.
                if (sawQuotedLine) {
                    // Only paragraphs continue lazily; an open quoted fence or HTML block ends at an unquoted line.
                    if (string.IsNullOrWhiteSpace(ln) || literalBlock.IsOpen) {
                        break;
                    }

                    // Only continue lazily when both sides look like paragraph content.
                    // A non-quoted list/item/code starter should end the blockquote instead of being swallowed into it.
                    if (inner.Count > 0) {
                        // An indented line that was taken as continuation text keeps the paragraph open.
                        if (innerSourceLines[inner.Count - 1].IsLazyQuoteContinuation && CountLeadingIndentColumns(inner[inner.Count - 1]) >= 4
                            || LooksLikeQuoteLazyContinuationPredecessor(inner, inner.Count - 1, options)) {
                            if (!TryNormalizeQuoteLazyContinuationLine(lines, j, options, out var normalizedLazyLine)) break;

                            inner.Add(normalizedLazyLine);
                            innerSourceLines.Add(new MarkdownSourceLineSlice(
                                normalizedLazyLine,
                                state.SourceLineOffset + j + 1,
                                GetLazyLineStartColumn(ln, options),
                                isLazyQuoteContinuation: true,
                                isQuoteContainerLine: true));
                            j++;
                            continue;
                        }

                        if (TryNormalizeQuoteLazyContinuationAfterListItem(inner[inner.Count - 1], lines, j, options, out var normalizedListLazyLine)) {
                            inner.Add(normalizedListLazyLine);
                            innerSourceLines.Add(new MarkdownSourceLineSlice(
                                normalizedListLazyLine,
                                state.SourceLineOffset + j + 1,
                                GetLazyLineStartColumn(ln, options),
                                isLazyQuoteContinuation: true,
                                isQuoteContainerLine: true));
                            j++;
                            continue;
                        }

                        if (TryNormalizeQuotedNestedQuoteContinuation(inner, ln, options, ref nestedQuoteEnd, out var normalizedNestedLazyLine)) {
                            inner.Add(normalizedNestedLazyLine);
                            innerSourceLines.Add(new MarkdownSourceLineSlice(
                                normalizedNestedLazyLine,
                                state.SourceLineOffset + j + 1,
                                GetLazyLineStartColumn(ln, options),
                                isLazyQuoteContinuation: true,
                                isQuoteContainerLine: true));
                            j++;
                            continue;
                        }
                    }

                    break;
                }

                break;
            }
            // Recursively parse inner content as a separate document
            var qb = new QuoteBlock();
            IReadOnlyList<MarkdownSyntaxNode> syntaxChildren = Array.Empty<MarkdownSyntaxNode>();
            if (CanParseSemanticQuoteAsSingleParagraph(inner, options, state)
                && !innerSourceLines.Exists(line => line.IsLazyQuoteContinuation)) {
                qb.ChildBlockList.Add(new ParagraphBlock(ParseJoinedParagraphLines(inner, options, state)));
            } else {
                var parsed = ParseNestedMarkdownBlocks(
                    innerSourceLines,
                    options,
                    state,
                    suppressBlockGenericAttributes: true);
                foreach (var b in parsed.Blocks) qb.ChildBlockList.Add(b);
                syntaxChildren = parsed.SyntaxChildren;
            }
            if (markerSourceSpans != null) {
                qb.ReplaceMarkerSourceSpans(markerSourceSpans);
                qb.SyntaxChildren = syntaxChildren;
            }
            doc.Add(qb); i = j; return true;
        }

        private static bool CanParseSemanticQuoteAsSingleParagraph(
            IReadOnlyList<string> lines,
            MarkdownLoadOptions options,
            MarkdownReaderState state) {
            if (state.CaptureSyntaxTree
                || options.GenericAttributes
                || options.BlockParserExtensions.Count != 0
                || lines == null
                || lines.Count == 0) {
                return false;
            }

            for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
                string line = lines[lineIndex] ?? string.Empty;
                if (string.IsNullOrWhiteSpace(line)
                    || (options.IndentedCodeBlocks && CountLeadingIndentColumns(line) >= 4)
                    || (options.Tables && LooksLikeTableRow(line))
                    || IsQuoteStarter(line)
                    || IsAtxHeading(line, out _, out _)
                    || IsCodeFenceOpen(line, out _, out _, out _)
                    || LooksLikeHr(line)
                    || IsUnorderedListLine(line)
                    || IsOrderedListLine(line, options)
                    || HtmlBlockParser.IsHtmlBlockStart(line, options)
                    || TryGetSetextHeadingUnderlineLevel(line, out _)
                    || LooksLikeReferenceDefinition(line)
                    || MayStartExtensionBlock(line, options)
                    || (options.DefinitionLists && ShouldTreatAsDefinitionLine(lines, lineIndex, options))) {
                    return false;
                }
            }

            return true;
        }

        // Callouts, TOC markers, footnotes, block images, containers, math blocks, abbreviation
        // definitions and definition markers each have their own block parser when enabled.
        private static bool MayStartExtensionBlock(string line, MarkdownLoadOptions options) {
            int index = 0;
            while (index < line.Length && (line[index] == ' ' || line[index] == '\t')) {
                index++;
            }

            if (index >= line.Length) {
                return false;
            }

            char first = line[index];
            char next = index + 1 < line.Length ? line[index + 1] : '\0';
            return first switch {
                '[' => (next == '!' && options.Callouts)
                    || (next == '^' && options.Footnotes)
                    || (options.TocPlaceholders && (next == '[' || next is 'T' or 't')),
                '{' => options.TocPlaceholders && next == ':',
                '!' => next == '[' && options.Images,
                ':' => options.CustomContainers || options.DefinitionLists,
                '$' => options.Math,
                '*' => next == '[' && options.Abbreviations,
                _ => false
            };
        }

        private static bool LooksLikeReferenceDefinition(string line) {
            int separator = line.IndexOf("]:", StringComparison.Ordinal);
            return separator > 0 && line.LastIndexOf('[', separator) >= 0;
        }
    }

    private static MarkdownSourceSpan? CreateQuoteMarkerSourceSpan(string line, int absoluteLineNumber, MarkdownReaderState state) {
        int markerColumn = GetQuoteMarkerStartColumn(line);
        return CreateSpan(state, absoluteLineNumber, markerColumn, absoluteLineNumber, markerColumn);
    }

    private static int GetQuoteMarkerStartColumn(string line) {
        if (string.IsNullOrEmpty(line)) {
            return 1;
        }

        int column = 1;
        int index = 0;
        while (index < line.Length) {
            char ch = line[index];
            if (ch == ' ') {
                column++;
                index++;
                continue;
            }

            if (ch == '\t') {
                column += 4 - ((column - 1) % 4);
                index++;
                continue;
            }

            break;
        }

        return column;
    }

    private static bool LooksLikeParagraphLine(IReadOnlyList<string>? lines, int index, MarkdownLoadOptions options) {
        if (lines == null || index < 0 || index >= lines.Count) return false;
        var line = lines[index] ?? string.Empty;
        if (string.IsNullOrWhiteSpace(line)) return false;
        if (CountLeadingSpaces(line) >= 4) return false;

        var t = line.TrimStart();

        // Block starters we do not want to lazily continue after.
        if (t.StartsWith(">", StringComparison.Ordinal)) return false;
        if (IsAtxHeading(t, out _, out _)) return false;
        if (LooksLikeHr(t)) return false;
        if (IsCodeFenceOpen(t, out _, out _, out _)) return false;
        if (LooksLikeTableRow(t)) return false;
        if (IsUnorderedListLine(t)) return false;
        if (IsParagraphInterruptingOrderedListLine(t, options)) return false;
        if (ShouldTreatAsDefinitionLine(lines, index, options)) return false;
        if (options.Callouts && IsCalloutHeader("> " + t, options, out _, out _)) return false; // callout marker is quote-prefixed in source

        return true;
    }

    private static bool LooksLikeQuoteLazyContinuationPredecessor(IReadOnlyList<string>? lines, int index, MarkdownLoadOptions options) {
        if (lines == null || index < 0 || index >= lines.Count) return false;
        var line = lines[index] ?? string.Empty;
        // An HTML block that cannot interrupt a paragraph is one when no paragraph is open before it.
        if (!EndsWithOpenParagraph(line, options)
            || ((index == 0 || !EndsWithOpenParagraph(lines[index - 1] ?? string.Empty, options)) && HtmlBlockParser.IsHtmlBlockStart(line, options))) {
            return false;
        }
        if (LooksLikeParagraphLine(lines, index, options)) return true;

        if (string.IsNullOrWhiteSpace(line)) return false;
        if (CountLeadingSpaces(line) >= 4) return false;

        return LooksLikeTableRow(line.TrimStart());
    }

    private static bool TryNormalizeQuotedNestedQuoteContinuation(IReadOnlyList<string> previousLines, string? currentLine, MarkdownLoadOptions options, ref (int Line, bool IsOpen) decided, out string normalized) {
        normalized = currentLine ?? string.Empty;
        string previousLine = previousLines[previousLines.Count - 1];
        if (string.IsNullOrWhiteSpace(previousLine) || string.IsNullOrWhiteSpace(currentLine)) return false;

        int previousQuoteDepth = GetLeadingQuoteMarkerDepth(previousLine);
        if (previousQuoteDepth == 0) return false;

        int currentQuoteDepth = GetLeadingQuoteMarkerDepth(currentLine);
        if (currentQuoteDepth >= previousQuoteDepth) return false;
        if (!NestedQuoteEndsWithOpenParagraph(previousLines, options, ref decided)) return false;

        var contentCandidate = StripLeadingQuoteMarkers(currentLine!, currentQuoteDepth);
        if (!TryNormalizeQuoteLazyContinuationLine(new[] { contentCandidate }, 0, options, out var normalizedCurrent)) return false;

        var content = normalizedCurrent.TrimStart();
        if (content.Length == 0) return false;

        var markerPrefix = CreateQuoteMarkerPrefix(previousQuoteDepth);
        normalized = markerPrefix + content;
        return true;
    }

    private static bool TryNormalizeQuoteLazyContinuationLine(IReadOnlyList<string>? lines, int index, MarkdownLoadOptions options, out string normalized) {
        var source = lines != null && index >= 0 && index < lines.Count ? (lines[index] ?? string.Empty) : string.Empty;
        normalized = source;
        if (string.IsNullOrWhiteSpace(source)) return false;
        if (HtmlBlockParser.IsParagraphInterruptingHtmlBlockStart(source, options)) return false;

        if (options.StrictListIndentation) {
            int indentColumns = CountLeadingIndentColumns(source);
            if (indentColumns >= 4) {
                // Too far in to start a block, so any text continues the paragraph. Four columns keep that true
                // when the quote's content is parsed.
                normalized = "    " + source.TrimStart(' ', '\t');
                return true;
            }

            // The line is outside the quote, so its marker starts a list whatever its number.
            if (IsUnorderedListLine(source) || IsOrderedListLine(source, options)) return false;
        }

        int leadingSpaces = CountLeadingSpaces(source);
        if (leadingSpaces == 0) {
            return LooksLikeParagraphLine(lines, index, options) ||
                LooksLikeTableRow(source.TrimStart());
        }

        if (leadingSpaces > 4) {
            return false;
        }

        var trimmed = source.TrimStart();
        if (trimmed.Length == 0) return false;
        if (trimmed.StartsWith(">", StringComparison.Ordinal)) return false;
        if (IsAtxHeading(trimmed, out _, out _)) return false;
        if (LooksLikeHr(trimmed)) return false;
        if (IsCodeFenceOpen(trimmed, out _, out _, out _)) return false;
        if (LooksLikeTableRow(trimmed)) return false;
        if (ShouldTreatAsDefinitionLine(lines, index, options)) return false;
        if (options.Callouts && IsCalloutHeader("> " + trimmed, options, out _, out _)) return false;

        if (IsUnorderedListLine(trimmed) || IsParagraphInterruptingOrderedListLine(trimmed, options)) {
            normalized = "\\" + trimmed;
            return true;
        }

        normalized = trimmed;
        return true;
    }

    private static int GetLazyLineStartColumn(string line, MarkdownLoadOptions options) =>
        GetLazyLineStartColumn(line, options.StrictListIndentation && CountLeadingIndentColumns(line) >= 4);

    // Continuation text is trimmed, or keeps four columns of its indentation.
    private static int GetLazyLineStartColumn(string line, bool keepsIndent) {
        int indentColumns = CountLeadingIndentColumns(line);
        return keepsIndent ? indentColumns - 3 : indentColumns + 1;
    }

    private static bool TryNormalizeQuoteLazyContinuationAfterListItem(string? previousLine, IReadOnlyList<string>? lines, int index, MarkdownLoadOptions options, out string normalized) {
        normalized = string.Empty;
        if (string.IsNullOrWhiteSpace(previousLine)) return false;
        if (!TryNormalizeQuoteLazyContinuationLine(lines, index, options, out var normalizedLazyLine)) return false;

        var previous = previousLine!;
        if (!IsUnorderedListLine(previous) &&
            !IsOrderedListLine(previous, options)) {
            return false;
        }
        if (!EndsWithOpenParagraph(previous, options)) return false;

        int continuationIndent = GetListContinuationIndent(previous, options);
        normalized = new string(' ', Math.Max(continuationIndent, 1)) + normalizedLazyLine;
        return true;
    }

    private static bool TryNormalizeQuotedListContinuationLine(string? previousLine, string? currentLine, MarkdownLoadOptions options, out string normalized) {
        normalized = currentLine ?? string.Empty;
        if (string.IsNullOrWhiteSpace(previousLine) || string.IsNullOrWhiteSpace(currentLine)) return false;

        var previous = previousLine!;
        if (!IsUnorderedListLine(previous) &&
            !IsOrderedListLine(previous, options)) {
            return false;
        }
        if (!EndsWithOpenParagraph(previous, options)) return false;

        int currentIndent = CountLeadingIndentColumns(currentLine!);
        var trimmed = currentLine!.TrimStart();
        if (trimmed.Length == 0) return false;
        if (trimmed.StartsWith(">", StringComparison.Ordinal)) return false;
        if (IsAtxHeading(trimmed, out _, out _)) return false;
        if (LooksLikeHr(trimmed)) return false;
        if (IsCodeFenceOpen(trimmed, out _, out _, out _)) return false;
        if (LooksLikeTableRow(trimmed)) return false;
        if (ShouldTreatAsDefinitionLine(new[] { currentLine }, 0, options)) return false;
        if (options.Callouts && IsCalloutHeader("> " + trimmed, options, out _, out _)) return false;
        if (IsUnorderedListLine(trimmed) || IsParagraphInterruptingOrderedListLine(trimmed, options)) return false;

        int continuationIndent = GetListContinuationIndent(previous, options);
        if (currentIndent == 0 &&
            TryGetRawListItemContentAfterMarker(previous, out var previousListContent, options) &&
            GetLeadingQuoteMarkerDepth(previousListContent) > 0) {
            normalized = new string(' ', Math.Max(continuationIndent, 1)) + trimmed;
            return true;
        }

        if (currentIndent <= 0) return false;
        if (currentIndent >= continuationIndent) return false;
        if (currentIndent + 1 != continuationIndent) return false;

        normalized = new string(' ', continuationIndent) + trimmed;
        return true;
    }

    private static bool TryNormalizeQuotedIndentedParagraphContinuation(string? previousLine, string? currentLine, MarkdownLoadOptions options, out string normalized) {
        normalized = currentLine ?? string.Empty;
        if (string.IsNullOrWhiteSpace(previousLine) || string.IsNullOrWhiteSpace(currentLine)) return false;

        // The indent check is the cheapest and rejects most lines, so it runs before the checks
        // on the previous line.
        int currentIndent = CountLeadingIndentColumns(currentLine!);
        if (currentIndent <= 0 || currentIndent > 4) return false;

        var previous = previousLine!;
        if (IsUnorderedListLine(previous) ||
            IsOrderedListLine(previous, options)) {
            return false;
        }

        if (!LooksLikeParagraphLine(new[] { previous }, 0, options)) return false;

        var trimmed = currentLine!.TrimStart();
        if (trimmed.Length == 0) return false;
        if (trimmed.StartsWith(">", StringComparison.Ordinal)) return false;
        if (IsAtxHeading(trimmed, out _, out _)) return false;
        if (LooksLikeHr(trimmed)) return false;
        if (IsCodeFenceOpen(trimmed, out _, out _, out _)) return false;
        if (LooksLikeTableRow(trimmed)) return false;
        if (ShouldTreatAsDefinitionLine(new[] { currentLine }, 0, options)) return false;
        if (options.Callouts && IsCalloutHeader("> " + trimmed, options, out _, out _)) return false;
        if (IsUnorderedListLine(trimmed) || IsParagraphInterruptingOrderedListLine(trimmed, options)) return false;

        normalized = trimmed;
        return true;
    }

    // A tag that cannot interrupt a paragraph goes on with the one before it in the same quote. The answer for the
    // last line asked about is kept, so a long run of tag lines is read once.
    private static bool NestedQuoteEndsWithOpenParagraph(IReadOnlyList<string> lines, MarkdownLoadOptions options, ref (int Line, bool IsOpen) decided) {
        bool isOpen = false;
        for (int index = lines.Count - 1; index >= 0; index--) {
            if (index == decided.Line) {
                isOpen = decided.IsOpen;
                break;
            }

            string line = lines[index] ?? string.Empty;
            if (EndsWithOpenParagraph(line, options)) {
                isOpen = true;
                break;
            }

            int depth = GetLeadingQuoteMarkerDepth(line);
            if (depth == 0 || index == 0 || GetLeadingQuoteMarkerDepth(lines[index - 1]) < depth) break;
            string content = StripLeadingQuoteMarkers(line, depth);
            if (!HtmlBlockParser.IsHtmlBlockStart(content, options) || HtmlBlockParser.IsParagraphInterruptingHtmlBlockStart(content, options)) break;
        }

        decided = (lines.Count - 1, isOpen);
        return isOpen;
    }

    // Only a paragraph takes a lazy continuation line. Looks through the quote and list markers of the
    // line for the block its containers end with.
    private static bool EndsWithOpenParagraph(string line, MarkdownLoadOptions options) {
        ReadOnlySpan<char> rest = line.AsSpan().TrimEnd();
        // Only this much of the line's end can be a thematic break, so the check runs at most once.
        int breakLength = 0;
        if (!rest.IsEmpty && rest[rest.Length - 1] is '-' or '*' or '_') {
            char marker = rest[rest.Length - 1];
            while (breakLength < rest.Length && (rest[rest.Length - 1 - breakLength] == marker || rest[rest.Length - 1 - breakLength] is ' ' or '\t')) breakLength++;
        }

        bool startsContainer = false;
        while (true) {
            rest = rest.TrimStart();
            if (rest.IsEmpty) return false;
            if (rest.Length <= breakLength && LooksLikeHr(rest.ToString())) return false;
            if (rest[0] == '>') {
                rest = rest.Slice(1);
                startsContainer = true;
                continue;
            }

            if (TryGetIndentedCodeListLead(rest, options, out _, out _, out _)) return false;
            if (!TryGetRawListItemContentStartIndex(rest, out int contentStart, options)) break;
            rest = rest.Slice(contentStart);
            startsContainer = true;
        }

        string content = rest.ToString();
        return !IsAtxHeading(content, out _, out _) && !IsCodeFenceOpen(content, out _, out _, out _)
            && !(startsContainer
                ? HtmlBlockParser.IsHtmlBlockStart(content, options)
                : HtmlBlockParser.IsParagraphInterruptingHtmlBlockStart(content, options));
    }

    private static int GetLeadingQuoteMarkerDepth(string? line) {
        if (string.IsNullOrWhiteSpace(line)) return 0;

        int depth = 0;
        int index = 0;
        while (index < line!.Length) {
            while (index < line.Length && line[index] == ' ') index++;
            if (index >= line.Length || line[index] != '>') break;
            depth++;
            index++;
            if (index < line.Length && line[index] == ' ') index++;
        }

        return depth;
    }

    private static string StripLeadingQuoteMarkers(string line, int markerDepth) {
        if (string.IsNullOrEmpty(line) || markerDepth <= 0) return line ?? string.Empty;

        int index = 0;
        int stripped = 0;
        while (index < line.Length && stripped < markerDepth) {
            while (index < line.Length && line[index] == ' ') index++;
            if (index >= line.Length || line[index] != '>') break;
            stripped++;
            index++;
            if (index < line.Length && line[index] == ' ') index++;
        }

        return index >= line.Length ? string.Empty : line.Substring(index);
    }

    private static string CreateQuoteMarkerPrefix(int markerDepth) {
        if (markerDepth <= 0) return string.Empty;
        return new string('>', markerDepth) + " ";
    }
}
