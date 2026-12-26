using System.Globalization;
using System.Text;

namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    private static bool IsParagraphInterruptingOrderedListLine(ReadOnlySpan<char> line, MarkdownLoadOptions? options = null) {
        return TryGetOrderedListMarkerInfo(line, options, out _, out int number, out int contentStartIndex, out _, out _)
               && number == 1
               && !IsWhiteSpaceFrom(line, contentStartIndex);
    }

    // A lone dash below item text is the underline of a heading, not an empty nested item.
    private static bool IsSingleDashUnderline(MarkdownSourceLines lines, int lineIndex, int continuationIndent, MarkdownLoadOptions options) {
        if (!options.StrictListIndentation || !options.Headings || lineIndex >= lines.Length) return false;

        int indent = lines.GetIndentColumns(lineIndex);
        if (indent < continuationIndent || indent > continuationIndent + 3) return false;

        ReadOnlySpan<char> text = lines.GetSpan(lineIndex).Trim();
        return text.Length == 1 && text[0] == '-';
    }

    private static bool IsParagraphInterruptingUnorderedListLine(ReadOnlySpan<char> line) {
        return TryGetUnorderedListMarkerInfo(line, out _, out int contentStartIndex)
               && !IsWhiteSpaceFrom(line, contentStartIndex);
    }

    private static bool LastCollectedLinePreservesIndentedContinuation(List<string> collected, MarkdownLoadOptions? options = null) {
        if (collected == null || collected.Count == 0) return false;

        for (int i = collected.Count - 1; i >= 0; i--) {
            var line = collected[i];
            if (string.IsNullOrWhiteSpace(line)) continue;
            if (!IsOrderedListLine(line, options, out _, out int number, out _, out _)) return false;
            return number != 1;
        }

        return false;
    }

    private static List<string> ConsumeListContinuationLines(
        MarkdownSourceLines lines,
        ref int nextIndex,
        int continuationIndent,
        string initialContent,
        MarkdownLoadOptions options,
        bool breakOnAnyOrderedListLine = false,
        List<MarkdownSourceLineSlice>? sourceLines = null,
        int absoluteLineOffset = 0,
        int initialLineIndex = -1,
        int initialStartColumn = 1,
        MarkdownReaderState? state = null) {
        if (lines == null) return new List<string> { initialContent ?? string.Empty };
        if (nextIndex < 0) nextIndex = 0;

        var collected = new List<string> { initialContent ?? string.Empty };
        if (sourceLines != null) {
            int initialAbsoluteLine = initialLineIndex >= 0
                ? absoluteLineOffset + initialLineIndex + 1
                : absoluteLineOffset + nextIndex + 1;
            sourceLines.Add(new MarkdownSourceLineSlice(initialContent ?? string.Empty, initialAbsoluteLine, initialStartColumn));
        }

        int k = nextIndex;
        // The item starts with indented code, and only code has followed.
        bool holdsCode = options.StrictListIndentation && options.IndentedCodeBlocks && CountLeadingIndentColumns(collected[0]) >= 4;
        // An item that starts with another list holds every line indented to its content.
        bool leadIsList = !holdsCode && options.StrictListIndentation && initialContent is { Length: > 1 }
            && (IsUnorderedListLine(initialContent.AsSpan()) || IsOrderedListLine(initialContent.AsSpan(), options));

        int contentLine = k;

        while (k < lines.Length) {
            if (leadIsList || holdsCode) {
                // The next line with text; blank lines before it are read once.
                contentLine = Math.Max(contentLine, k);
                while (contentLine < lines.Length && lines.IsBlank(contentLine)) contentLine++;
                if (contentLine < lines.Length && lines.GetIndentColumns(contentLine) >= continuationIndent + (holdsCode ? 4 : 0)) {
                    for (; k <= contentLine; k++) {
                        string contained = leadIsList && k < contentLine ? string.Empty : StripLeadingIndentColumns(lines[k] ?? string.Empty, continuationIndent);
                        collected.Add(contained);
                        sourceLines?.Add(new MarkdownSourceLineSlice(contained, absoluteLineOffset + k + 1, contained.Length == 0 ? 1 : continuationIndent + 1));
                    }

                    continue;
                }
            }

            // Only lines the item keeps become strings; the checks read the source in place.
            bool mayStartListItem = lines.MayStartListItem(k);
            bool collectingLeadFencedCode = TryGetOpenLeadFencedCode(collected, out _, out _, out _);

            if (collectingLeadFencedCode) {
                if (lines.IsBlank(k)) {
                    collected.Add(string.Empty);
                    sourceLines?.Add(new MarkdownSourceLineSlice(string.Empty, absoluteLineOffset + k + 1, 1));
                    k++;
                    continue;
                }

                int fencedIndentColumns = lines.GetIndentColumns(k);
                if (fencedIndentColumns < continuationIndent) {
                    break;
                }

                string fencedContent = StripLeadingIndentColumns(lines[k] ?? string.Empty, continuationIndent);
                int fencedStartColumn = continuationIndent + 1;
                sourceLines?.Add(new MarkdownSourceLineSlice(fencedContent, absoluteLineOffset + k + 1, fencedStartColumn));
                collected.Add(fencedContent);
                k++;
                continue;
            }

            int lineIndentColumns = lines.GetIndentColumns(k);
            int relativeLineIndentColumns = state?.CaptureSyntaxTree == false || state?.UseRelativeListMarkerIndent == true
                ? Math.Max(0, lineIndentColumns - state.ListMarkerIndentOffset)
                : lineIndentColumns;
            bool underIndentedMarkerContinuation = options.StrictListIndentation
                && relativeLineIndentColumns > 3
                && lineIndentColumns < continuationIndent;
            var listLine = mayStartListItem ? lines.GetSpan(k) : default;
            bool breakOnOrderedListLine = breakOnAnyOrderedListLine ||
                (initialLineIndex >= 0 && lineIndentColumns < lines.GetIndentColumns(initialLineIndex)) ||
                (options.StrictListIndentation && lineIndentColumns < continuationIndent) ||
                (mayStartListItem && IsMarkdigDefinitionLazyOrderedListBoundary(state, k, listLine, options));

            // Stop before the next list item (including nested items).
            if (!underIndentedMarkerContinuation && mayStartListItem &&
                !(IsSingleDashUnderline(lines, k, continuationIndent, options) && EndsWithOpenParagraph(collected[collected.Count - 1], options) && !holdsCode) &&
                ((options.StrictListIndentation && lineIndentColumns >= continuationIndent && !string.IsNullOrWhiteSpace(collected[collected.Count - 1])
                    ? IsParagraphInterruptingUnorderedListLine(listLine)
                    : IsUnorderedListLine(listLine)) ||
                (breakOnOrderedListLine ? IsOrderedListLine(listLine, options) : IsParagraphInterruptingOrderedListLine(listLine, options)))) {
                break;
            }

            // Stop before nested blocks; they are handled as child blocks of the list item.
            if (lineIndentColumns >= continuationIndent) {
                var slice = StripLeadingIndentColumns(lines[k] ?? string.Empty, continuationIndent);
                var sliceTrim = slice.TrimStart();
                if (state != null
                    && TryConsumeNestedStandaloneGenericAttributeLine(
                        lines,
                        k,
                        continuationIndent,
                        options,
                        state,
                        NestedStandaloneGenericAttributeTarget.Any,
                        out _,
                        out _,
                        out _)) {
                    break;
                }

                if (IsCodeFenceOpen(slice, out _, out _, out _)) break;
                if (IsCustomContainerOpeningLine(slice, options)) break;
                if (StartsHeadingOrRule(slice, sliceTrim, options)
                    && !holdsCode
                    && EndsWithOpenParagraph(collected[collected.Count - 1], options)
                    && !HtmlBlockParser.IsHtmlBlockStart(collected[0], options)) break;
                if (sliceTrim.StartsWith(">", StringComparison.Ordinal)) {
                    // More lines of the quote that the item starts with; any other quote is a block of its own.
                    if (!IsQuoteStarter(collected[0]) || string.IsNullOrWhiteSpace(collected[collected.Count - 1]) || !IsQuoteStarter(slice)) break;
                    collected.Add(slice);
                    sourceLines?.Add(new MarkdownSourceLineSlice(slice, absoluteLineOffset + k + 1, continuationIndent + 1));
                    k++;
                    continue;
                }

                if (options.HtmlBlocks && sliceTrim.StartsWith("<", StringComparison.Ordinal)) {
                    // Avoid breaking on angle-bracket autolinks like "<https://...>".
                    if (!TryParseAngleAutolink(sliceTrim, 0, out _, out _, out _) &&
                        (string.IsNullOrWhiteSpace(collected[collected.Count - 1])
                            ? HtmlBlockParser.IsHtmlBlockStart(slice, options)
                            : HtmlBlockParser.IsParagraphInterruptingHtmlBlockStart(slice, options))) break;
                }

                // Indented code block inside list item: continuationIndent + 4 spaces.
                if (options.IndentedCodeBlocks) {
                    if (lineIndentColumns >= continuationIndent + 4 &&
                        !(options.StrictListIndentation && EndsWithOpenParagraph(collected[collected.Count - 1], options) && !holdsCode) &&
                        !LastCollectedLinePreservesIndentedContinuation(collected, options)) break;
                }

                // Table inside list item: a pipe row followed by an alignment/row.
                if (options.Tables && LooksLikeTableRow(sliceTrim)) {
                    int peek = k + 1;
                    if (peek < lines.Length && lines.GetIndentColumns(peek) >= continuationIndent) {
                        var nextSlice = StripLeadingIndentColumns(lines[peek] ?? string.Empty, continuationIndent).TrimStart();
                        // Reduce false positives: require an alignment row, or explicit outer pipes on both rows.
                        bool curOuter = sliceTrim.Length > 0 && sliceTrim[0] == '|' && sliceTrim[sliceTrim.Length - 1] == '|';
                        bool nextOuter = nextSlice.Length > 0 && nextSlice[0] == '|' && nextSlice[nextSlice.Length - 1] == '|';
                        if (IsAlignmentRow(nextSlice) || (curOuter && nextOuter)) break;
                    }
                }
            }

            if (lines.IsBlank(k)) {
                if (collected.Count == 1 && string.IsNullOrWhiteSpace(collected[0])) {
                    break;
                }

                // Keep blank lines only if followed by an indented continuation line; otherwise end item.
                int peek = k + 1;
                if (peek >= lines.Length) break;
                if (lines.MayStartListItem(peek)) {
                    var next = lines.GetSpan(peek);
                    bool nextBreakOnOrderedListLine = breakOnAnyOrderedListLine ||
                        IsMarkdigDefinitionLazyOrderedListBoundary(state, peek, next, options);
                    if (IsUnorderedListLine(next) ||
                        (nextBreakOnOrderedListLine ? IsOrderedListLine(next, options) : IsParagraphInterruptingOrderedListLine(next, options))) {
                        break;
                    }
                }
                int nextIndentColumns = lines.GetIndentColumns(peek);
                if (nextIndentColumns < continuationIndent) break;

                collected.Add(string.Empty);
                sourceLines?.Add(new MarkdownSourceLineSlice(string.Empty, absoluteLineOffset + k + 1, 1));
                k++;
                continue;
            }

            int indentColumns = lineIndentColumns;
            if (indentColumns < continuationIndent) {
                if (collected.Count > 0 &&
                    !holdsCode &&
                    !string.IsNullOrWhiteSpace(collected[collected.Count - 1]) &&
                    (options.StrictListIndentation || LooksLikeParagraphLine(collected, collected.Count - 1, options)) &&
                    EndsWithOpenParagraph(collected[collected.Count - 1], options) &&
                    (collected.Count > 1 || !(CountLeadingIndentColumns(collected[0]) >= 4 || HtmlBlockParser.IsHtmlBlockStart(collected[0], options))) &&
                    TryNormalizeListLazyContinuationLine(lines, k, options, breakOnOrderedListLine, out var normalizedLazyLine)) {
                    collected.Add(normalizedLazyLine);
                    if (state != null) {
                        state.LazyListContinuationSeen = true;
                        // A lazy line continues the paragraph; it cannot be the underline of a heading.
                        state.SuppressedSetextHeadingUnderlineLines.Add(k);
                    }
                    sourceLines?.Add(new MarkdownSourceLineSlice(
                        normalizedLazyLine,
                        absoluteLineOffset + k + 1,
                        indentColumns + 1,
                        isLazyQuoteContinuation: true));
                    k++;
                    continue;
                }

                break;
            }

            // Strip the required indent; keep the remainder as-is (including additional indentation).
            string cont = StripLeadingIndentColumns(lines[k] ?? string.Empty, continuationIndent);
            int startColumn = continuationIndent + 1;
            startColumn += CountLeadingIndentColumns(cont);
            cont = cont.TrimStart();
            collected.Add(cont);
            holdsCode = false;
            sourceLines?.Add(new MarkdownSourceLineSlice(cont, absoluteLineOffset + k + 1, startColumn));
            k++;
        }

        nextIndex = k;
        return collected;
    }

    // A line of an item that ends the paragraph before it. Dashes make that paragraph a heading instead.
    private static bool StartsHeadingOrRule(string line, string trimmed, MarkdownLoadOptions options) =>
        trimmed.Length > 0 && trimmed[0] is '#' or '*' or '_'
        && CountLeadingIndentColumns(line) < 4
        && (options.Headings && IsAtxHeading(trimmed, out _, out _) || LooksLikeHr(trimmed));

    private static bool IsImmediateListLeadBoundary(
        MarkdownSourceLines lines,
        int nextIndex,
        int continuationIndent,
        MarkdownLoadOptions options,
        bool breakOnAnyOrderedListLine,
        MarkdownReaderState? state) {
        if (lines == null || nextIndex >= lines.Length) {
            return true;
        }

        int lineIndentColumns = lines.GetIndentColumns(nextIndex);
        int relativeLineIndentColumns = state?.CaptureSyntaxTree == false || state?.UseRelativeListMarkerIndent == true
            ? Math.Max(0, lineIndentColumns - state.ListMarkerIndentOffset)
            : lineIndentColumns;
        bool underIndentedMarkerContinuation = options.StrictListIndentation
            && relativeLineIndentColumns > 3
            && lineIndentColumns < continuationIndent;
        if (underIndentedMarkerContinuation || IsSingleDashUnderline(lines, nextIndex, continuationIndent, options)) {
            return false;
        }

        if (lines.IsBlank(nextIndex)) {
            return state?.CaptureSyntaxTree == false && EndsItemAfterBlankLine(lines, nextIndex, continuationIndent, options);
        }

        if (!lines.MayStartListItem(nextIndex)) {
            return false;
        }

        var line = lines.GetSpan(nextIndex);
        if (IsUnorderedListLine(line)) {
            return true;
        }

        bool breakOnOrderedListLine = breakOnAnyOrderedListLine
            || (options.StrictListIndentation && lineIndentColumns < continuationIndent)
            || IsMarkdigDefinitionLazyOrderedListBoundary(state, nextIndex, line, options);
        return breakOnOrderedListLine
            ? IsOrderedListLine(line, options)
            : IsParagraphInterruptingOrderedListLine(line, options);
    }

    // The usual end of a list: one blank line, then a line outside the item. Without fenced code an item
    // line can still open a fence that keeps the lines after it.
    private static bool EndsItemAfterBlankLine(MarkdownSourceLines lines, int blankIndex, int continuationIndent, MarkdownLoadOptions options) {
        int next = blankIndex + 1;
        return options.FencedCode && (next >= lines.Length || lines.GetIndentColumns(next) < continuationIndent);
    }

    private static bool IsMarkdigDefinitionLazyOrderedListBoundary(
        MarkdownReaderState? state,
        int lineIndex,
        ReadOnlySpan<char> line,
        MarkdownLoadOptions? options = null) {
        return state?.IsMarkdigDefinitionListBody == true &&
            state.LazyQuoteContinuationLines.Contains(lineIndex) &&
            IsOrderedListLine(line, options);
    }

    private static bool TryGetOpenLeadFencedCode(
        IReadOnlyList<string>? collected,
        out string language,
        out char fenceChar,
        out int fenceLength) {
        language = string.Empty;
        fenceChar = '\0';
        fenceLength = 0;

        if (collected == null || collected.Count == 0) {
            return false;
        }

        if (!IsCodeFenceOpen(collected[0] ?? string.Empty, out language, out fenceChar, out fenceLength)) {
            return false;
        }

        for (int i = 1; i < collected.Count; i++) {
            if (IsCodeFenceClose(collected[i] ?? string.Empty, fenceChar, fenceLength)) {
                return false;
            }
        }

        return true;
    }

    private static bool TryNormalizeListLazyContinuationLine(IReadOnlyList<string>? lines, int index, MarkdownLoadOptions options, bool breakOnAnyOrderedListLine, out string normalized) {
        var source = lines != null && index >= 0 && index < lines.Count ? (lines[index] ?? string.Empty) : string.Empty;
        normalized = source;
        if (string.IsNullOrWhiteSpace(source)) return false;

        var trimmed = source.TrimStart();
        if (trimmed.Length == 0) return false;
        if (trimmed.StartsWith(">", StringComparison.Ordinal)) return false;
        if (IsAtxHeading(trimmed, out _, out _)) return false;
        if (LooksLikeHr(trimmed)) return false;
        if (IsCodeFenceOpen(trimmed, out _, out _, out _)) return false;
        // A table still starts here, but a pipe on its own is paragraph text.
        if (options.StrictListIndentation ? StartsTable(lines is MarkdownSourceLines sourceLines ? sourceLines : lines!.ToArray(), index, options) : LooksLikeTableRow(trimmed)) return false;
        if (ShouldTreatAsDefinitionLine(lines, index, options)) return false;
        if (options.Callouts && IsCalloutHeader("> " + trimmed, options, out _, out _)) return false;
        int sourceIndentColumns = CountLeadingIndentColumns(source);
        if (IsUnorderedListLine(trimmed)) {
            if (sourceIndentColumns <= 3) return false;
            normalized = trimmed;
            return true;
        }

        if (breakOnAnyOrderedListLine ? IsOrderedListLine(trimmed, options) : IsParagraphInterruptingOrderedListLine(trimmed, options)) {
            if (sourceIndentColumns <= 3) return false;
            normalized = trimmed;
            return true;
        }

        if (HtmlBlockParser.IsParagraphInterruptingHtmlBlockStart(source, options)) {
            return false;
        }

        normalized = trimmed;
        return true;
    }

    private static bool TryConsumeNestedStandaloneGenericAttributeLine(
        MarkdownSourceLines lines,
        int index,
        int continuationIndent,
        MarkdownLoadOptions options,
        MarkdownReaderState state,
        NestedStandaloneGenericAttributeTarget target,
        out MarkdownAttributeSet attributes,
        out string sourceText,
        out MarkdownSourceSpan? sourceSpan) {
        attributes = MarkdownAttributeSet.Empty;
        sourceText = string.Empty;
        sourceSpan = null;

        if (!ShouldParseNestedStandaloneGenericAttributes(options, state, index)
            || lines == null
            || index < 0
            || index + 1 >= lines.Length) {
            return false;
        }

        var line = lines[index] ?? string.Empty;
        if (CountLeadingIndentColumns(line) < continuationIndent) {
            return false;
        }

        var slice = StripLeadingIndentColumns(line, continuationIndent);
        var attributeIndent = CountLeadingIndentColumns(slice);
        if (attributeIndent > 3) {
            return false;
        }

        var attributeCandidate = StripLeadingIndentColumns(slice, attributeIndent).TrimEnd();
        if (!MarkdownGenericAttributeParser.TryConsumeLeadingAttributeBlock(
                attributeCandidate,
                out var remaining,
                out attributes,
                out var consumedLength)
            || !string.IsNullOrWhiteSpace(remaining)
            || consumedLength != attributeCandidate.Length
            || attributes.IsEmpty) {
            attributes = MarkdownAttributeSet.Empty;
            return false;
        }

        if (!IsNestedStandaloneGenericAttributeTarget(lines, index + 1, continuationIndent, options, state, target)) {
            attributes = MarkdownAttributeSet.Empty;
            return false;
        }

        sourceText = attributeCandidate.Substring(0, consumedLength);
        var absoluteLine = state.SourceLineOffset + index + 1;
        var startColumn = continuationIndent + attributeIndent + 1;
        sourceSpan = CreateSpan(
            state,
            absoluteLine,
            startColumn,
            absoluteLine,
            startColumn + sourceText.Length - 1);
        return true;
    }

    private static bool IsNestedStandaloneGenericAttributeTarget(
        MarkdownSourceLines lines,
        int index,
        int continuationIndent,
        MarkdownLoadOptions options,
        MarkdownReaderState state,
        NestedStandaloneGenericAttributeTarget target) {
        if (lines == null || index < 0 || index >= lines.Length) {
            return false;
        }

        var next = lines[index] ?? string.Empty;
        if (CountLeadingIndentColumns(next) < continuationIndent) {
            return false;
        }

        var nextSlice = StripLeadingIndentColumns(next, continuationIndent);
        if ((target == NestedStandaloneGenericAttributeTarget.Any || target == NestedStandaloneGenericAttributeTarget.FencedCode)
            && IsCodeFenceOpen(nextSlice, out _, out _, out _)) {
            return true;
        }

        if ((target == NestedStandaloneGenericAttributeTarget.Any || target == NestedStandaloneGenericAttributeTarget.List)
            && ((options.OrderedLists && IsOrderedListLine(nextSlice, options))
                || (options.UnorderedLists && IsUnorderedListLine(nextSlice)))) {
            return true;
        }

        if ((target == NestedStandaloneGenericAttributeTarget.Any || target == NestedStandaloneGenericAttributeTarget.Paragraph)
            && options.Paragraphs
            && LooksLikeParagraphLine(new[] { nextSlice }, 0, options)) {
            return true;
        }

        if ((target == NestedStandaloneGenericAttributeTarget.Any || target == NestedStandaloneGenericAttributeTarget.CustomContainer)
            && options.CustomContainers
            && IsCustomContainerOpeningLine(nextSlice, options)) {
            return true;
        }

        if (target != NestedStandaloneGenericAttributeTarget.Any && target != NestedStandaloneGenericAttributeTarget.Table) {
            return false;
        }

        var tableLines = new List<string>();
        for (int i = index; i < lines.Length; i++) {
            var line = lines[i] ?? string.Empty;
            if (CountLeadingIndentColumns(line) < continuationIndent) {
                break;
            }

            var sliced = StripLeadingIndentColumns(line, continuationIndent);
            if (string.IsNullOrWhiteSpace(sliced)) {
                break;
            }

            tableLines.Add(sliced);
            if (tableLines.Count >= 2 && !LooksLikeTableRow(sliced.TrimStart()) && !IsAlignmentRow(sliced.TrimStart())) {
                break;
            }
        }

        return tableLines.Count > 0 && StartsTable(tableLines.ToArray(), 0, options, state);
    }

    private static bool TryParseNestedQuoteBlock(MarkdownSourceLines lines, ref int index, int itemLevelAbs, int continuationIndent, MarkdownLoadOptions options, MarkdownReaderState state, out IMarkdownBlock? quote) {
        quote = null;
        if (lines == null || index < 0 || index >= lines.Length) return false;

        string line = lines[index] ?? string.Empty;
        if (CountLeadingIndentColumns(line) < continuationIndent) return false;
        if (!StartsWithMarkerAfterIndent(line, continuationIndent, maximumAdditionalColumns: 3, marker: '>')) return false;
        string slice = StripLeadingIndentColumns(line, continuationIndent);
        if (CountLeadingIndentColumns(slice) > 3) return false;
        if (!slice.TrimStart().StartsWith(">", StringComparison.Ordinal)) return false;

        int j = index;
        var collected = new List<string>();
        var collectedSourceLines = new List<MarkdownSourceLineSlice>();
        bool sawQuotedLine = false;
        string? lastQuoteContent = null;
        string quoteContentBeforeLast = string.Empty;
        bool lastLineIsLazy = false;
        var nestedQuoteOptions = GetNestedListQuoteOptions(options, state);
        var literalBlock = new QuotedLiteralBlockState(state);
        while (j < lines.Length) {
            string raw = lines[j] ?? string.Empty;
            if (string.IsNullOrWhiteSpace(raw)) {
                break;
            }

            if (CountLeadingIndentColumns(raw) < continuationIndent) break;
            string part = StripLeadingIndentColumns(raw, continuationIndent);

            if (string.IsNullOrWhiteSpace(part)) {
                break;
            }

            if (CountLeadingIndentColumns(part) <= 3 && part.TrimStart().StartsWith(">", StringComparison.Ordinal)) {
                int markerStartColumn = continuationIndent + CountLeadingIndentColumns(part) + 1;
                string quoteContent = StripSingleQuoteMarker(part);
                if (TryNormalizeQuotedListContinuationLine(lastQuoteContent, quoteContent, options, out var normalizedQuotedLine)) {
                    quoteContent = normalizedQuotedLine;
                } else if (TryNormalizeQuotedIndentedParagraphContinuation(lastQuoteContent, quoteContent, options, out var normalizedQuotedParagraphLine)) {
                    quoteContent = normalizedQuotedParagraphLine;
                }

                string collectedLine = "> " + quoteContent;
                // Callout-like text inside quoted fenced code or an HTML block is literal; otherwise a callout header
                // starts its own block, as it does at the top level.
                if (!literalBlock.Continue(quoteContent)) {
                    if (collected.Count > 0
                        && nestedQuoteOptions.Callouts
                        && IsCalloutHeader(collectedLine, nestedQuoteOptions, out _, out _)) {
                        break;
                    }

                    if (!literalBlock.TryOpenFence(quoteContent, nestedQuoteOptions)) {
                        literalBlock.TryOpenNestedHtmlBlock(quoteContent, lines, j, continuationIndent, nestedQuoteOptions);
                    }
                }

                collected.Add(collectedLine);
                collectedSourceLines.Add(new MarkdownSourceLineSlice(
                    collectedLine,
                    state.SourceLineOffset + j + 1,
                    markerStartColumn));
                sawQuotedLine = true;
                quoteContentBeforeLast = lastQuoteContent ?? string.Empty;
                lastQuoteContent = quoteContent;
                lastLineIsLazy = false;
                j++;
                continue;
            }

            // Match the top-level quote parser's lazy continuation behavior inside list items too.
            if (!sawQuotedLine || literalBlock.IsOpen) break;
            if (IsNestedListLineForParentItem(raw, itemLevelAbs, continuationIndent, options)) break;
            var previousQuoteContent = lastQuoteContent;
            if (previousQuoteContent == null || previousQuoteContent.Length == 0) break;
            var quoteContext = new[] { quoteContentBeforeLast, previousQuoteContent, part };
            if (!(lastLineIsLazy && CountLeadingIndentColumns(previousQuoteContent) >= 4
                    || LooksLikeQuoteLazyContinuationPredecessor(quoteContext, 1, options)) ||
                !TryNormalizeQuoteLazyContinuationLine(quoteContext, 2, options, out var normalizedLazyLine)) break;

            collected.Add(normalizedLazyLine);
            collectedSourceLines.Add(new MarkdownSourceLineSlice(
                normalizedLazyLine,
                state.SourceLineOffset + j + 1,
                GetLazyLineStartColumn(raw, keepsIndent: normalizedLazyLine.StartsWith("    ", StringComparison.Ordinal))));
            quoteContentBeforeLast = previousQuoteContent;
            lastQuoteContent = normalizedLazyLine;
            lastLineIsLazy = true;
            j++;
        }

        if (collected.Count == 0) return false;

        var (blocks, _) = ParseNestedMarkdownBlocks(collectedSourceLines, nestedQuoteOptions, state);
        if (blocks.Count > 0 && blocks[0] is QuoteBlock or CalloutBlock) {
            quote = blocks[0];
            index = j;
            return true;
        }
        return false;
    }

    private static MarkdownLoadOptions GetNestedListQuoteOptions(MarkdownLoadOptions options, MarkdownReaderState state) {
        if (!options.Callouts
            || options.CalloutTitleMode != MarkdownCalloutTitleMode.UntitledOnly) {
            return options;
        }

        return GetSharedDerivedOptions(options, state, MarkdownReaderDerivedOptions.ListItemQuote, static source => {
            var nestedOptions = CloneOptionsWithoutFrontMatter(source);
            nestedOptions.Callouts = false;
            return nestedOptions;
        });
    }

    private static bool IsNestedListLineForParentItem(string line, int itemLevelAbs, int continuationIndent, MarkdownLoadOptions options) {
        if (string.IsNullOrWhiteSpace(line)) return false;
        if (CountLeadingIndentColumns(line) < continuationIndent) return false;

        if (options.OrderedLists &&
            IsOrderedListLine(line, options, out int orderedLevelAbs) &&
            orderedLevelAbs >= itemLevelAbs + 1) {
            return true;
        }

        if (options.UnorderedLists &&
            IsUnorderedListLine(line, out int unorderedLevelAbs) &&
            unorderedLevelAbs >= itemLevelAbs + 1) {
            return true;
        }

        return false;
    }

    private static string StripSingleQuoteMarker(string line) {
        if (string.IsNullOrEmpty(line)) return string.Empty;
        var trimmed = line.TrimStart();
        if (!trimmed.StartsWith(">", StringComparison.Ordinal)) return trimmed;
        return trimmed.Length >= 2 && trimmed[1] == ' ' ? trimmed.Substring(2) : trimmed.Substring(1);
    }

    private static int GetQuoteContentStartColumn(string line) {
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

        if (index < line.Length && line[index] == '>') {
            column++;
            index++;
        }

        if (index < line.Length && line[index] == ' ') {
            column++;
        }

        return column;
    }

    private static bool TryParseNestedCustomContainerBlock(
        MarkdownSourceLines lines,
        ref int index,
        int continuationIndent,
        MarkdownLoadOptions options,
        MarkdownReaderState state,
        out CustomContainerBlock? container,
        out MarkdownSyntaxNode? syntaxNode) {

        container = null;
        syntaxNode = null;
        if (lines == null || index < 0 || index >= lines.Length || !options.CustomContainers) return false;

        var attributeSourceText = string.Empty;
        MarkdownAttributeSet attributeSet = MarkdownAttributeSet.Empty;
        MarkdownSourceSpan? attributeSourceSpan = null;
        if (TryConsumeNestedStandaloneGenericAttributeLine(
                lines,
                index,
                continuationIndent,
                options,
                state,
                NestedStandaloneGenericAttributeTarget.CustomContainer,
                out attributeSet,
                out attributeSourceText,
                out attributeSourceSpan)) {
            index++;
            if (index >= lines.Length) {
                return false;
            }
        }

        string line = lines[index] ?? string.Empty;
        if (CountLeadingIndentColumns(line) < continuationIndent) return false;

        string slice = StripLeadingIndentColumns(line, continuationIndent);
        if (!IsCustomContainerOpeningLine(slice, options)) return false;

        var collected = new List<string>();
        int j = index;
        while (j < lines.Length) {
            string raw = lines[j] ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(raw) && CountLeadingIndentColumns(raw) < continuationIndent) {
                break;
            }

            collected.Add(string.IsNullOrWhiteSpace(raw)
                ? string.Empty
                : StripLeadingIndentColumns(raw, continuationIndent));
            j++;
        }

        if (!CustomContainerParser.TryGetContainerLineCount(collected, 0, out var lineCount) || lineCount <= 0) {
            return false;
        }

        var endIndex = Math.Min(lines.Length, index + lineCount);
        var sourceLines = BuildListItemNestedSourceLines(lines, continuationIndent, index, endIndex, state);
        var (blocks, syntaxChildren) = ParseNestedMarkdownBlocks(sourceLines, options, state);
        if (blocks.Count == 0 || blocks[0] is not CustomContainerBlock parsedContainer) {
            return false;
        }

        container = parsedContainer;
        if (!attributeSet.IsEmpty && container.Attributes.IsEmpty) {
            container.SetAttributes(attributeSet);
            MarkdownGenericAttributeSourceSpans.Set(container, attributeSourceText, attributeSourceSpan);
        }

        if (syntaxChildren.Count > 0 && syntaxChildren[0].Kind == MarkdownSyntaxKind.CustomContainer) {
            syntaxNode = syntaxChildren[0];
        }

        index = endIndex;
        return true;
    }

    private static bool TryParseNestedTableBlock(MarkdownSourceLines lines, ref int index, int continuationIndent, MarkdownLoadOptions options, MarkdownReaderState state, out TableBlock? table) {
        table = null;
        if (lines == null || index < 0 || index >= lines.Length) return false;
        if (!options.Tables) return false;

        var attributeSourceText = string.Empty;
        MarkdownAttributeSet attributeSet = MarkdownAttributeSet.Empty;
        MarkdownSourceSpan? attributeSourceSpan = null;
        if (TryConsumeNestedStandaloneGenericAttributeLine(
                lines,
                index,
                continuationIndent,
                options,
                state,
                NestedStandaloneGenericAttributeTarget.Table,
                out attributeSet,
                out attributeSourceText,
                out attributeSourceSpan)) {
            index++;
            if (index >= lines.Length) {
                return false;
            }
        }

        string line = lines[index] ?? string.Empty;
        if (CountLeadingIndentColumns(line) < continuationIndent) return false;
        // A table row has at least one pipe.
        if (line.IndexOf('|') < 0) return false;
        string slice = StripLeadingIndentColumns(line, continuationIndent);
        if (!LooksLikeTableRow(slice.TrimStart())) return false;

        int j = index;
        var collected = new List<string>();
        var collectedSourceLines = new List<MarkdownSourceLineSlice>();
        while (j < lines.Length) {
            string raw = lines[j] ?? string.Empty;
            if (CountLeadingIndentColumns(raw) < continuationIndent) break;
            string part = StripLeadingIndentColumns(raw, continuationIndent);
            if (string.IsNullOrWhiteSpace(part)) break;
            // Stop when the row no longer looks table-ish.
            if (!LooksLikeTableRow(part.TrimStart()) && !IsAlignmentRow(part.TrimStart())) break;
            collected.Add(part);
            collectedSourceLines.Add(new MarkdownSourceLineSlice(
                part,
                state.SourceLineOffset + j + 1,
                continuationIndent + 1));
            j++;
        }

        if (collected.Count == 0) return false;
        var (blocks, _) = ParseNestedMarkdownBlocks(collectedSourceLines, options, state);
        if (blocks.Count == 0 || blocks[0] is not TableBlock parsedTable) {
            if (!TryParseCollectedNestedBlock(collected, options, state, index, out TableBlock? fallbackTable) || fallbackTable == null) {
                return false;
            }

            parsedTable = fallbackTable;
        }

        table = parsedTable;
        if (!attributeSet.IsEmpty && table.Attributes.IsEmpty) {
            table.SetAttributes(attributeSet);
            MarkdownGenericAttributeSourceSpans.Set(table, attributeSourceText, attributeSourceSpan);
        }

        index = j;
        return true;
    }

    private static bool TryParseCollectedNestedBlock<TBlock>(
        List<string> lines,
        MarkdownLoadOptions options,
        MarkdownReaderState state,
        int lineOffset,
        out TBlock? block)
        where TBlock : class, IMarkdownBlock {
        block = null;
        if (lines == null || lines.Count == 0) return false;

        var nested = ParseBlocksFromLines(lines.ToArray(), options, state, lineOffset: lineOffset);
        if (nested.Count == 0 || nested[0] is not TBlock parsedBlock) {
            return false;
        }

        block = parsedBlock;
        return true;
    }

    private static bool TryParseNestedHtmlBlock(MarkdownSourceLines lines, ref int index, int continuationIndent, MarkdownLoadOptions options, MarkdownReaderState state, out IMarkdownBlock? block) {
        block = null;
        if (lines == null || index < 0 || index >= lines.Length) return false;
        if (!options.HtmlBlocks) return false;

        string line = lines[index] ?? string.Empty;
        if (CountLeadingIndentColumns(line) < continuationIndent) return false;
        if (FirstNonWhiteSpaceCharacter(line) != '<') return false;
        string slice = StripLeadingIndentColumns(line, continuationIndent);
        string sliceTrim = slice.TrimStart();
        if (!sliceTrim.StartsWith("<", StringComparison.Ordinal)) return false;
        if (TryParseAngleAutolink(sliceTrim, 0, out _, out _, out _)) return false;

        // Collect contiguous indented lines and let HtmlBlockParser decide the extent.
        int j = index;
        var collected = new List<string>();
        while (j < lines.Length) {
            string raw = lines[j] ?? string.Empty;
            if (string.IsNullOrWhiteSpace(raw)) {
                // Allow unindented blank lines inside HTML blocks within list items.
                collected.Add(string.Empty);
                j++;
                continue;
            }
            if (CountLeadingIndentColumns(raw) < continuationIndent) break;
            collected.Add(StripLeadingIndentColumns(raw, continuationIndent));
            j++;
        }
        if (collected.Count == 0) return false;

        int local = 0;
        var tempDoc = MarkdownDocument.Create();
        var parser = new HtmlBlockParser();
        if (!parser.TryParse(collected.ToArray(), ref local, options, tempDoc, state)) return false;
        if (tempDoc.Blocks.Count != 1) return false;

        block = tempDoc.Blocks[0];
        index = index + local;
        return true;
    }

}
