namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    internal sealed class ParagraphParser : MarkdownSourceLinesBlockParser {
        public override bool TryParse(MarkdownSourceLines lines, ref int i, MarkdownLoadOptions options, MarkdownDocument doc, MarkdownReaderState state) {
            if (!options.Paragraphs) return false;
            // Paragraph begins when none of the other block starters match.
            char first = lines.GetFirstNonWhiteSpaceCharacter(i);
            bool mayInterrupt = MayStartParagraphInterrupter(first, options);
            if (mayInterrupt
                ? IsAtxHeading(lines[i], out _, out _) ||
                IsCodeFenceOpen(lines[i], out _, out _, out _) ||
                StartsTable(lines, i, options, state) ||
                IsParagraphInterruptingThematicBreakLine(lines[i]) ||
                IsParagraphInterruptingUnorderedListLine(lines[i]) ||
                IsOrderedListLine(lines[i], options) ||
                IsCustomContainerOpeningLine(lines[i], options) ||
                (options.Callouts && IsCalloutHeader(lines[i], options, out _, out _)) ||
                IsQuoteStarter(lines[i]) ||
                HtmlBlockParser.IsParagraphInterruptingHtmlBlockStart(lines[i], options) ||
                (IsReferenceLinkDefinitionStarter(lines, i, options) && !ShouldTreatReferenceDefinitionAsGenericAttributeParagraph(lines, i, options, state)) ||
                IsAbbreviationDefinitionStarter(lines[i], options) ||
                IsFootnoteDefinitionStarter(lines[i], options) ||
                (options.StandaloneImageBlocks && IsImageLine(lines[i]))
                : StartsTable(lines, i, options, state)) return false;

            // A first line that only needed the table check has passed every check the loop makes.
            int j = mayInterrupt || first == '\0' ? i : i + 1;
            while (j < lines.Length && !lines.IsBlank(j) &&
                   (j > i && options.StrictListIndentation && lines.GetIndentColumns(j) >= 4
                   // Four columns of indentation after the first line are continuation text, never a new block.
                   || (MayStartParagraphInterrupter(lines.GetFirstNonWhiteSpaceCharacter(j), options)
                   ? !IsAtxHeading(lines[j], out _, out _) &&
                   !IsCodeFenceOpen(lines[j], out _, out _, out _) &&
                   !StartsTable(lines, j, options, state) &&
                   !IsParagraphInterruptingThematicBreakLine(lines[j]) &&
                   !IsParagraphInterruptingUnorderedListLine(lines[j]) &&
                   !IsParagraphInterruptingOrderedListLine(lines[j], options) &&
                   !IsCustomContainerOpeningLine(lines[j], options) &&
                   (!options.Callouts || !IsCalloutHeader(lines[j], options, out _, out _)) &&
                   !IsQuoteStarter(lines[j]) &&
                   !HtmlBlockParser.IsParagraphInterruptingHtmlBlockStart(lines[j], options) &&
                   !IsParagraphTerminatingReferenceLinkDefinition(lines, i, j, options, state) &&
                   !IsAbbreviationDefinitionStarter(lines[j], options) &&
                   !IsFootnoteDefinitionStarter(lines[j], options) &&
                   !(options.StandaloneImageBlocks && IsImageLine(lines[j]))
                   : !StartsTable(lines, j, options, state)))) {
                // The underline ends a heading of several lines; text after it is a new paragraph.
                bool isUnderline = j > i && options.Headings
                    && lines.GetFirstNonWhiteSpaceCharacter(j) is '=' or '-'
                    && TryGetSetextHeadingUnderlineLevel(lines[j], out _)
                    && !IsSetextHeadingUnderlineSuppressed(state, j);
                j++;
                if (isUnderline) break;
            }
            if (j == i) return false;

            // Common semantic parsing frequently produces single-line paragraphs with no
            // generic-attribute work. Avoid materializing a temporary line list only to join
            // the same line again before parsing its inlines.
            if (!state.CaptureSyntaxTree && !options.GenericAttributes && j == i + 1) {
                // The joined text of a single line is the line without trailing white space, taken
                // straight from the source rather than through a string of the whole line.
                lines.GetSlice(i, out var lineText, out int lineStart, out int lineEnd);
                while (lineStart < lineEnd && lineText[lineStart] is ' ' or '\t') lineStart++;
                int trimmedEnd = lineEnd;
                while (trimmedEnd > lineStart && char.IsWhiteSpace(lineText[trimmedEnd - 1])) trimmedEnd--;
                if (!TryParseInlinesInPlace(lineText, lineStart, trimmedEnd, options, state, out InlineSequence inlines)) {
                    var singleLineText = lineStart == 0 && trimmedEnd == lineText.Length
                        ? lineText
                        : lineText.Substring(lineStart, trimmedEnd - lineStart);
                    inlines = ParseInlines(singleLineText, options, state);
                }

                doc.Add(new ParagraphBlock(inlines));
                i = j;
                return true;
            }

            if (!state.CaptureSyntaxTree && !options.GenericAttributes && state.SourceTextMap == null
                && TryJoinPlainParagraphLines(lines, i, j, options, state, out var joinedText, out var joinedSoftBreaks)) {
                // Generic attributes are off on this path, so the new paragraph has no attribute layout to record.
                var plainParagraph = new ParagraphBlock(ParseInlines(joinedText, options, state, CreateSemanticLineBreakMap(joinedText, joinedSoftBreaks)));
                doc.Add(plainParagraph);
                i = j;
                return true;
            }

            var paragraphLines = new List<string>(j - i);
            for (var lineIndex = i; lineIndex < j; lineIndex++) {
                paragraphLines.Add(lines[lineIndex]);
            }

            var underlineLineIndex = i + paragraphLines.Count - 1;
            if (!IsSetextHeadingUnderlineSuppressed(state, underlineLineIndex) &&
                TryParseSetextHeadingParagraphLines(paragraphLines, options, out int level, out string headingText)) {
                var contentLines = paragraphLines.GetRange(0, paragraphLines.Count - 1);
                MarkdownAttributeSet headingAttributes = MarkdownAttributeSet.Empty;
                MarkdownSourceSpan? headingAttributeSpan = null;
                string? headingAttributeSourceText = null;
                if (ShouldParseHeadingGenericAttributes(options, state) && contentLines.Count > 0) {
                    var lastContentLineIndex = contentLines.Count - 1;
                    if (MarkdownGenericAttributeParser.TryConsumeTrailingAttributeBlock(
                        contentLines[lastContentLineIndex],
                        out var lineWithoutAttributeBlock,
                        out headingAttributes,
                        out var attributeStart,
                        out var attributeEnd,
                        requireLeadingWhitespace: true)) {
                        var attributeLine = contentLines[lastContentLineIndex];
                        var absoluteAttributeLine = state.SourceLineOffset + i + lastContentLineIndex + 1;
                        headingAttributeSourceText = attributeLine.Substring(attributeStart, attributeEnd - attributeStart + 1);
                        var attributeStartColumn = AdvanceSourceColumn(1, attributeLine, attributeStart);
                        var attributeEndColumn = AdvanceSourceColumn(1, attributeLine, attributeEnd + 1) - 1;
                        headingAttributeSpan = CreateSpan(
                            state,
                            absoluteAttributeLine,
                            attributeStartColumn,
                            absoluteAttributeLine,
                            attributeEndColumn);
                        contentLines[lastContentLineIndex] = lineWithoutAttributeBlock;
                        while (contentLines.Count > 0 && string.IsNullOrWhiteSpace(contentLines[contentLines.Count - 1])) {
                            contentLines.RemoveAt(contentLines.Count - 1);
                        }
                    }
                }

                var (headingInlineText, headingSourceMap) = JoinParagraphLinesWithSourceMap(contentLines, state.SourceLineOffset + i, options, state);
                var heading = new HeadingBlock(level, ParseInlines(headingInlineText, options, state, headingSourceMap));
                if (contentLines.Count > 0
                    && ShouldSuppressAutoIdentifierForLiteralHeadingGenericAttribute(contentLines, options, state)) {
                    heading.SuppressAutomaticIdentifier();
                }
                heading.SetAttributes(headingAttributes);
                MarkdownGenericAttributeSourceSpans.Set(heading, headingAttributeSourceText, headingAttributeSpan);
                var underline = paragraphLines[paragraphLines.Count - 1] ?? string.Empty;
                var trimmedUnderline = underline.Trim();
                var markerStartColumn = underline.IndexOf(trimmedUnderline, StringComparison.Ordinal) + 1;
                var markerEndColumn = markerStartColumn + trimmedUnderline.Length - 1;
                var markerLineOffset = paragraphLines.Count - 1;
                var absoluteMarkerLine = state.SourceLineOffset + i + paragraphLines.Count;
                heading.SetLevelSourceInfo(markerLineOffset, markerStartColumn, markerEndColumn);
                heading.SetSetextUnderlineMarkerSourceInfo(
                    markerLineOffset,
                    markerStartColumn,
                    markerEndColumn,
                    trimmedUnderline,
                    CreateSpan(state, absoluteMarkerLine, markerStartColumn, absoluteMarkerLine, markerEndColumn));
                if (contentLines.Count > 0) {
                    heading.SetTextSourceInfo(
                        0,
                        GetFirstNonWhitespaceColumn(contentLines[0]),
                        contentLines.Count - 1,
                        GetTrimmedEndColumn(contentLines[contentLines.Count - 1]));
                }
                doc.Add(heading);
                i = j;
                return true;
            }

            MarkdownAttributeSet paragraphAttributes = MarkdownAttributeSet.Empty;
            MarkdownSourceSpan? paragraphAttributeSpan = null;
            string? paragraphAttributeSourceText = null;
            string paragraphAttributeConsumedWhitespace = string.Empty;
            bool suppressGenericAttributeSeparator = false;
            bool suppressGenericAttributeMetadata = false;
            bool suppressInlineAutolinks = false;
            if (ShouldParseParagraphGenericAttributes(options, state, i) && paragraphLines.Count > 0) {
                var lastLineIndex = paragraphLines.Count - 1;
                if (IsStandaloneGenericAttributeContinuationLine(paragraphLines, lastLineIndex)) {
                    paragraphLines.RemoveAt(lastLineIndex);
                    RemoveTrailingHardBreakMarkerBeforeConsumedAttributeLine(paragraphLines, options);
                } else if (!IsStandaloneGenericAttributeBeforeBlockquote(paragraphLines, lines, j)
                    && TryConsumeParagraphTrailingGenericAttributes(
                    paragraphLines[lastLineIndex],
                    options,
                    state,
                    out var lineWithoutAttributeBlock,
                    out paragraphAttributes,
                    out var attributeStart,
                    out var attributeEnd,
                    out paragraphAttributeConsumedWhitespace,
                    out suppressGenericAttributeSeparator,
                    out suppressGenericAttributeMetadata,
                    out suppressInlineAutolinks)) {
                    var attributeLine = paragraphLines[lastLineIndex];
                    var absoluteAttributeLine = state.SourceLineOffset + i + lastLineIndex + 1;

                    if (!suppressGenericAttributeMetadata) {
                        paragraphAttributeSourceText = attributeLine.Substring(attributeStart, attributeEnd - attributeStart + 1);
                        var attributeStartColumn = AdvanceSourceColumn(1, attributeLine, attributeStart);
                        var attributeEndColumn = AdvanceSourceColumn(1, attributeLine, attributeEnd + 1) - 1;
                        paragraphAttributeSpan = CreateSpan(
                            state,
                            absoluteAttributeLine,
                            attributeStartColumn,
                            absoluteAttributeLine,
                            attributeEndColumn);
                    }

                    paragraphLines[lastLineIndex] = lineWithoutAttributeBlock;
                    while (paragraphLines.Count > 0 && string.IsNullOrWhiteSpace(paragraphLines[paragraphLines.Count - 1])) {
                        paragraphLines.RemoveAt(paragraphLines.Count - 1);
                    }
                }
            }

            ConsumeLeadingSoftBreakGenericAttributeContinuationLines(paragraphLines, options, state, i, out var paragraphLineStartColumns);
            var (text, sourceMap) = JoinParagraphLinesWithSourceMap(paragraphLines, state.SourceLineOffset + i, options, state, paragraphLineStartColumns);
            var inlineOptions = suppressInlineAutolinks ? CloneOptionsWithoutInlineAutolinks(options) : options;
            var paragraph = new ParagraphBlock(ParseInlines(text, inlineOptions, state, sourceMap));
            paragraph.SetAttributes(paragraphAttributes);
            paragraph.GenericAttributeConsumedWhitespace = paragraphAttributeConsumedWhitespace;
            paragraph.GenericAttributeSuppressSeparator = suppressGenericAttributeSeparator;
            MarkdownGenericAttributeSourceSpans.Set(paragraph, paragraphAttributeSourceText, paragraphAttributeSpan);
            if (!IsQuoteContainerParagraph(state, i, j)) {
                PromoteNestedInlineGenericAttributesToParagraph(paragraph, options);
            }
            doc.Add(paragraph);
            i = j; return true;
        }

        /// <summary>
        /// Joins paragraph lines <paramref name="start"/> to <paramref name="end"/> - 1 straight from the source
        /// text, as <c>JoinParagraphLines</c> does for a semantic parse. Declines, leaving the lines untouched,
        /// when a line holds something that needs the full join: an HTML delimiter or a code span that does not
        /// close on its line, a backslash
        /// hard break, or a possible setext underline.
        /// </summary>
        private static bool TryJoinPlainParagraphLines(
            MarkdownSourceLines lines,
            int start,
            int end,
            MarkdownLoadOptions options,
            MarkdownReaderState state,
            out string text,
            out List<int>? softBreaks) {
            text = string.Empty;
            softBreaks = null;
            if (lines.GetFirstNonWhiteSpaceCharacter(end - 1) is '=' or '-') {
                return false;
            }

            int capacity = end - start - 1;
            for (int index = start; index < end; index++) {
                lines.GetSlice(index, out var line, out int lineStart, out int lineEnd);
                capacity += lineEnd - lineStart;
                if (!ClosesCodeSpans(line, lineStart, lineEnd, line.IndexOf('<', lineStart, lineEnd - lineStart) >= 0)) {
                    return false;
                }

                int trimmedEnd = lineEnd;
                while (trimmedEnd > lineStart && char.IsWhiteSpace(line[trimmedEnd - 1])) trimmedEnd--;
                if (trimmedEnd > lineStart && line[trimmedEnd - 1] == '\\') {
                    return false;
                }
            }

            int absoluteLineOffset = state.SourceLineOffset + start;
            var builder = MarkdownStringBuilderCache.Acquire(capacity);
            bool previousHardBreak = false;
            for (int index = start; index < end; index++) {
                lines.GetSlice(index, out var line, out int lineStart, out int lineEnd);
                while (lineStart < lineEnd && line[lineStart] is ' ' or '\t') lineStart++;

                int trailingSpaces = 0;
                while (trailingSpaces < 2 && lineEnd - trailingSpaces > lineStart && line[lineEnd - trailingSpaces - 1] == ' ') trailingSpaces++;
                int trimmedEnd = lineEnd;
                while (trimmedEnd > lineStart && char.IsWhiteSpace(line[trimmedEnd - 1])) trimmedEnd--;
                bool hasFollowingLine = index + 1 < end;
                bool hardBreak = trailingSpaces >= 2 || (hasFollowingLine && options.SoftLineBreaksAsHardLineBreaks);

                int paragraphLine = index - start;
                if (paragraphLine > 0) {
                    bool lazyQuoteBreak = !previousHardBreak &&
                        (IsLazyQuoteContinuationLine(state, absoluteLineOffset + paragraphLine - 1) ||
                         IsLazyQuoteContinuationLine(state, absoluteLineOffset + paragraphLine));
                    if (lazyQuoteBreak) (softBreaks ??= new List<int>()).Add(builder.Length);
                    builder.Append(previousHardBreak || lazyQuoteBreak ? "\n" : " ");
                }
                builder.Append(line, lineStart, trimmedEnd - lineStart);
                previousHardBreak = hardBreak;
            }

            text = MarkdownStringBuilderCache.GetStringAndRelease(builder);
            return true;
        }

        // Every block that can interrupt a paragraph, except a table, starts with one of these
        // characters after white space; a line starting otherwise only needs the table check.
        private static bool MayStartParagraphInterrupter(char first, MarkdownLoadOptions options) =>
            first is '#' or '`' or '~' or '-' or '*' or '_' or '+' or ':' or '>' or '<' or '[' or '!'
            || char.IsDigit(first)
            || (options.ListExtras && first is >= 'a' and <= 'z' or >= 'A' and <= 'Z');

        private static bool ShouldSuppressAutoIdentifierForLiteralHeadingGenericAttribute(
            IReadOnlyList<string> contentLines,
            MarkdownLoadOptions options,
            MarkdownReaderState state) {
            if (contentLines == null || contentLines.Count == 0) {
                return false;
            }

            for (int lineIndex = 0; lineIndex < contentLines.Count; lineIndex++) {
                if (MarkdownReader.ShouldSuppressAutoIdentifierForLiteralHeadingGenericAttribute(contentLines[lineIndex], options, state)) {
                    return true;
                }
            }

            return false;
        }

        private static bool IsQuoteContainerParagraph(MarkdownReaderState state, int startIndex, int endExclusiveIndex) {
            if (state == null || state.QuoteContainerLines.Count == 0) {
                return false;
            }

            for (var lineIndex = startIndex; lineIndex < endExclusiveIndex; lineIndex++) {
                if (state.QuoteContainerLines.Contains(lineIndex)) {
                    return true;
                }
            }

            return false;
        }

        private static bool TryConsumeParagraphTrailingGenericAttributes(
            string line,
            MarkdownLoadOptions options,
            MarkdownReaderState state,
            out string lineWithoutAttributeBlock,
            out MarkdownAttributeSet attributes,
            out int attributeStart,
            out int attributeEnd,
            out string consumedWhitespace,
            out bool suppressGenericAttributeSeparator,
            out bool suppressGenericAttributeMetadata,
            out bool suppressInlineAutolinks) {
            consumedWhitespace = string.Empty;
            suppressGenericAttributeSeparator = false;
            suppressGenericAttributeMetadata = false;
            suppressInlineAutolinks = false;

            if (MarkdownGenericAttributeParser.TryConsumeTrailingAttributeBlock(
                line,
                out lineWithoutAttributeBlock,
                out attributes,
                out attributeStart,
                out attributeEnd,
                requireLeadingWhitespace: true)) {
                if (attributeStart >= lineWithoutAttributeBlock.Length) {
                    consumedWhitespace = line.Substring(
                        lineWithoutAttributeBlock.Length,
                        attributeStart - lineWithoutAttributeBlock.Length);
                }

                return true;
            }

            if (!MarkdownGenericAttributeParser.TryConsumeTrailingAttributeBlock(
                line,
                out lineWithoutAttributeBlock,
                out attributes,
                out attributeStart,
                out attributeEnd,
                requireLeadingWhitespace: false)) {
                return false;
            }

            if (IsNoSpaceBareAutolinkParagraphAttribute(line, lineWithoutAttributeBlock, attributeStart, options)) {
                suppressGenericAttributeSeparator = true;
                suppressInlineAutolinks = true;
                return true;
            }

            if (IsNoSpaceAbbreviationParagraphAttribute(line, lineWithoutAttributeBlock, attributeStart, options, state)) {
                suppressGenericAttributeSeparator = true;
                return true;
            }

            if (IsNoSpaceCharacterReferenceParagraphAttribute(line, lineWithoutAttributeBlock, attributeStart)) {
                suppressGenericAttributeSeparator = true;
                suppressGenericAttributeMetadata = true;
                attributes = MarkdownAttributeSet.Empty;
                return true;
            }

            if (IsNoSpacePlainTextParagraphAttribute(line, lineWithoutAttributeBlock, attributeStart)) {
                suppressGenericAttributeSeparator = true;
                return true;
            }

            lineWithoutAttributeBlock = line;
            attributes = MarkdownAttributeSet.Empty;
            attributeStart = -1;
            attributeEnd = -1;
            return false;
        }

        private static bool IsStandaloneGenericAttributeContinuationLine(
            IReadOnlyList<string> paragraphLines,
            int lineIndex) =>
            paragraphLines != null
            && paragraphLines.Count > 1
            && lineIndex >= 0
            && lineIndex < paragraphLines.Count
            && IsStandaloneGenericAttributeOnlyLine(paragraphLines[lineIndex]);

        private static void RemoveTrailingHardBreakMarkerBeforeConsumedAttributeLine(
            List<string> paragraphLines,
            MarkdownLoadOptions options) {
            if (paragraphLines == null || paragraphLines.Count == 0) {
                return;
            }

            var previousIndex = paragraphLines.Count - 1;
            var previous = paragraphLines[previousIndex] ?? string.Empty;
            var trimmed = previous.TrimEnd();
            if (options?.BackslashHardBreaks == true && trimmed.EndsWith("\\", StringComparison.Ordinal)) {
                paragraphLines[previousIndex] = trimmed.Substring(0, trimmed.Length - 1);
                return;
            }

            if (EndsWithTwoSpaces(previous)) {
                paragraphLines[previousIndex] = trimmed;
            }
        }

        private static bool IsStandaloneGenericAttributeBeforeBlockquote(
            IReadOnlyList<string> paragraphLines,
            MarkdownSourceLines lines,
            int nextLineIndex) {
            if (paragraphLines == null
                || paragraphLines.Count != 1
                || lines == null
                || nextLineIndex < 0
                || nextLineIndex >= lines.Length
                || !IsStandaloneGenericAttributeOnlyLine(paragraphLines[0])) {
                return false;
            }

            for (var index = nextLineIndex; index < lines.Length; index++) {
                if (lines.IsBlank(index)) {
                    continue;
                }

                return IsQuoteStarter(lines[index]);
            }

            return false;
        }

        private static bool IsStandaloneGenericAttributeOnlyLine(string? line) {
            if (string.IsNullOrWhiteSpace(line)) {
                return false;
            }

            var leading = CountLeadingSpaces(line!);
            var content = line!.Substring(leading).TrimEnd();
            return MarkdownGenericAttributeParser.TryConsumeLeadingAttributeBlock(
                    content,
                    out var remaining,
                    out _,
                    out var consumedLength)
                && consumedLength == content.Length
                && string.IsNullOrWhiteSpace(remaining);
        }

        private static void ConsumeLeadingSoftBreakGenericAttributeContinuationLines(
            List<string> paragraphLines,
            MarkdownLoadOptions options,
            MarkdownReaderState state,
            int paragraphStartLineIndex,
            out IReadOnlyList<int>? lineStartColumns) {
            lineStartColumns = null;
            if (!ShouldParseParagraphGenericAttributes(options, state, paragraphStartLineIndex)
                || paragraphLines == null
                || paragraphLines.Count < 2) {
                return;
            }

            List<int>? columns = null;
            for (var lineIndex = 1; lineIndex < paragraphLines.Count; lineIndex++) {
                var line = paragraphLines[lineIndex] ?? string.Empty;
                var leading = CountLeadingSpaces(line);
                var content = line.Substring(leading);
                if (!MarkdownGenericAttributeParser.TryConsumeLeadingAttributeBlock(
                        content,
                        out var remaining,
                        out var attributes,
                        out var consumedLength)
                    || attributes.IsEmpty
                    || string.IsNullOrWhiteSpace(remaining)) {
                    continue;
                }

                var remainingStart = 0;
                while (remainingStart < remaining.Length && char.IsWhiteSpace(remaining[remainingStart])) {
                    remainingStart++;
                }

                if (remainingStart >= remaining.Length) {
                    continue;
                }

                columns ??= CreateDefaultLineStartColumns(paragraphLines.Count);
                columns[lineIndex] = leading + consumedLength + remainingStart + 1;
                paragraphLines[lineIndex] = remaining.Substring(remainingStart);
            }

            lineStartColumns = columns;
        }

        private static List<int> CreateDefaultLineStartColumns(int count) {
            var columns = new List<int>(count);
            for (var i = 0; i < count; i++) {
                columns.Add(1);
            }

            return columns;
        }

        private static bool IsNoSpaceBareAutolinkParagraphAttribute(
            string line,
            string lineWithoutAttributeBlock,
            int attributeStart,
            MarkdownLoadOptions options) {
            if (string.IsNullOrEmpty(line)
                || string.IsNullOrWhiteSpace(lineWithoutAttributeBlock)
                || attributeStart <= 0
                || attributeStart > line.Length
                || char.IsWhiteSpace(line[attributeStart - 1])) {
                return false;
            }

            var candidate = lineWithoutAttributeBlock.Trim();
            if (candidate.Length == 0 || candidate.IndexOfAny(new[] { ' ', '\t', '\r', '\n' }) >= 0) {
                return false;
            }

            if (options.AutolinkUrls && StartsWithHttp(candidate, 0, options, out int httpEnd) && httpEnd == candidate.Length) {
                return true;
            }

            if (options.AutolinkWwwUrls && StartsWithWww(candidate, 0, options, out int wwwEnd) && wwwEnd == candidate.Length) {
                return true;
            }

            return options.AutolinkBareSchemeUrls
                && TryConsumeBareSchemeAutolink(candidate, 0, options, out int schemeEnd, out _, out _)
                && schemeEnd == candidate.Length;
        }

        private static bool IsNoSpaceAbbreviationParagraphAttribute(
            string line,
            string lineWithoutAttributeBlock,
            int attributeStart,
            MarkdownLoadOptions options,
            MarkdownReaderState state) {
            if (options?.Abbreviations != true
                || state == null
                || state.Abbreviations.Count == 0
                || string.IsNullOrEmpty(line)
                || string.IsNullOrEmpty(lineWithoutAttributeBlock)
                || attributeStart <= 0
                || attributeStart > line.Length
                || char.IsWhiteSpace(line[attributeStart - 1])) {
                return false;
            }

            for (int position = 0; position < lineWithoutAttributeBlock.Length; position++) {
                if (TryConsumeAbbreviation(lineWithoutAttributeBlock, position, state, out var definition)
                    && position + definition.Label.Length == lineWithoutAttributeBlock.Length) {
                    return true;
                }
            }

            return false;
        }

        private static bool IsNoSpacePlainTextParagraphAttribute(
            string line,
            string lineWithoutAttributeBlock,
            int attributeStart) {
            if (string.IsNullOrEmpty(line)
                || string.IsNullOrWhiteSpace(lineWithoutAttributeBlock)
                || attributeStart <= 0
                || attributeStart > line.Length
                || char.IsWhiteSpace(line[attributeStart - 1])) {
                return false;
            }

            var candidate = lineWithoutAttributeBlock.TrimEnd();
            if (EndsWithEscapedCharacterReference(candidate)) {
                return true;
            }

            if (EndsWithCharacterReference(candidate)) {
                return false;
            }

            return candidate.Length > 0
                && !EndsWithNoSpaceInlineGenericAttributeTarget(candidate);
        }

        private static bool IsNoSpaceCharacterReferenceParagraphAttribute(
            string line,
            string lineWithoutAttributeBlock,
            int attributeStart) {
            if (string.IsNullOrEmpty(line)
                || string.IsNullOrWhiteSpace(lineWithoutAttributeBlock)
                || attributeStart <= 0
                || attributeStart > line.Length
                || char.IsWhiteSpace(line[attributeStart - 1])) {
                return false;
            }

            var candidate = lineWithoutAttributeBlock.TrimEnd();
            return !EndsWithEscapedCharacterReference(candidate)
                && EndsWithCharacterReference(candidate);
        }

        private static bool EndsWithCharacterReference(string candidate) {
            if (string.IsNullOrEmpty(candidate) || candidate[candidate.Length - 1] != ';') {
                return false;
            }

            var ampersand = candidate.LastIndexOf('&');
            return ampersand >= 0
                && CommonMarkCharacterReference.TryDecode(candidate, ampersand, out int consumed, out _)
                && ampersand + consumed == candidate.Length;
        }

        private static bool EndsWithEscapedCharacterReference(string candidate) {
            if (string.IsNullOrEmpty(candidate) || candidate[candidate.Length - 1] != ';') {
                return false;
            }

            var ampersand = candidate.LastIndexOf('&');
            return ampersand > 0
                && candidate[ampersand - 1] == '\\'
                && !IsEscapedFinalCharacter(candidate.Substring(0, ampersand))
                && CommonMarkCharacterReference.TryDecode(candidate, ampersand, out int consumed, out _)
                && ampersand + consumed == candidate.Length;
        }

        private static bool EndsWithNoSpaceInlineGenericAttributeTarget(string candidate) {
            var last = candidate[candidate.Length - 1];
            if (IsEscapedFinalCharacter(candidate)) {
                return false;
            }

            if (last == ')'
                || last == ']'
                || last == '*'
                || last == '_'
                || last == '>') {
                return true;
            }

            if (last == '`') {
                return EndsWithClosingCodeSpan(candidate);
            }

            return last switch {
                '~' => EndsWithDelimitedRun(candidate, "~~") || HasEarlierDelimiter(candidate, "~", 1),
                '^' => HasEarlierDelimiter(candidate, "^", 1),
                '+' => EndsWithDelimitedRun(candidate, "++"),
                '=' => EndsWithDelimitedRun(candidate, "=="),
                _ => false
            };
        }

        private static bool IsEscapedFinalCharacter(string candidate) {
            if (string.IsNullOrEmpty(candidate) || candidate.Length < 2 || !IsBackslashEscapable(candidate[candidate.Length - 1])) {
                return false;
            }

            var slashCount = 0;
            for (var index = candidate.Length - 2; index >= 0 && candidate[index] == '\\'; index--) {
                slashCount++;
            }

            return slashCount % 2 == 1;
        }

        private static bool EndsWithClosingCodeSpan(string candidate) {
            var closingStart = candidate.Length - 1;
            while (closingStart > 0 && candidate[closingStart - 1] == '`') {
                closingStart--;
            }

            if (closingStart == 0) {
                return false;
            }

            var delimiter = candidate.Substring(closingStart);
            return candidate.LastIndexOf(delimiter, closingStart - 1, StringComparison.Ordinal) >= 0;
        }

        private static bool EndsWithDelimitedRun(string candidate, string delimiter) =>
            candidate.EndsWith(delimiter, StringComparison.Ordinal)
            && HasEarlierDelimiter(candidate, delimiter, delimiter.Length);

        private static bool HasEarlierDelimiter(string candidate, string delimiter, int closingLength) {
            var closingStart = candidate.Length - closingLength;
            return closingStart > 0
                && candidate.LastIndexOf(delimiter, closingStart - 1, StringComparison.Ordinal) >= 0;
        }

        private static MarkdownLoadOptions CloneOptionsWithoutInlineAutolinks(MarkdownLoadOptions source) {
            var clone = CloneOptionsWithoutFrontMatter(source);
            clone.AutolinkUrls = false;
            clone.AutolinkWwwUrls = false;
            clone.AutolinkBareSchemeUrls = false;
            clone.AutolinkEmails = false;
            return clone;
        }

        private static bool IsFootnoteDefinitionStarter(string line, MarkdownLoadOptions options) {
            if (options?.Footnotes != true || string.IsNullOrWhiteSpace(line)) {
                return false;
            }

            int leading = 0;
            while (leading < line.Length && line[leading] == ' ') {
                leading++;
            }

            if (leading >= 4 || (leading < line.Length && line[leading] == '\t')) {
                return false;
            }

            var trimmed = line.TrimStart();
            if (!(trimmed.Length > 4 && trimmed[0] == '[' && trimmed[1] == '^')) {
                return false;
            }

            int rb = trimmed.IndexOf(']');
            return rb >= 2
                   && rb + 1 < trimmed.Length
                   && trimmed[rb + 1] == ':';
        }

        private static int GetFirstNonWhitespaceColumn(string line) {
            if (string.IsNullOrEmpty(line)) {
                return 1;
            }

            int column = 1;
            for (int i = 0; i < line.Length; i++) {
                char ch = line[i];
                if (ch != ' ' && ch != '\t') {
                    return column;
                }

                column += ch == '\t' ? 4 - ((column - 1) % 4) : 1;
            }

            return column;
        }

        private static int GetTrimmedEndColumn(string line) {
            if (string.IsNullOrEmpty(line)) {
                return 1;
            }

            int endIndex = line.Length - 1;
            while (endIndex >= 0 && char.IsWhiteSpace(line[endIndex])) {
                endIndex--;
            }

            if (endIndex < 0) {
                return 1;
            }

            int column = 1;
            for (int i = 0; i <= endIndex; i++) {
                char ch = line[i];
                if (ch == '\t') {
                    column += 4 - ((column - 1) % 4);
                } else if (i < endIndex) {
                    column++;
                }
            }

            return column;
        }

        private static bool IsReferenceLinkDefinitionStarter(MarkdownSourceLines lines, int index, MarkdownLoadOptions options) {
            return TryParseReferenceLinkDefinition(lines, index, options, out _, out _, out _, out _);
        }

        private static bool ShouldTreatReferenceDefinitionAsGenericAttributeParagraph(
            MarkdownSourceLines lines,
            int index,
            MarkdownLoadOptions options,
            MarkdownReaderState state) =>
            state?.PendingGenericAttributeBlock != null
            && IsStandaloneAttributeReferenceDefinitionParagraphTarget(lines, index, options);

        private static bool IsAbbreviationDefinitionStarter(string line, MarkdownLoadOptions options) =>
            options?.Abbreviations == true && TryParseAbbreviationDefinition(line, 0, null, out _, out _, out _, out _, out _, out _);

        private static bool IsParagraphTerminatingReferenceLinkDefinition(
            MarkdownSourceLines lines,
            int paragraphStartIndex,
            int index,
            MarkdownLoadOptions options,
            MarkdownReaderState state) {
            if (ShouldTreatReferenceDefinitionAsGenericAttributeParagraph(lines, index, options, state)) {
                return false;
            }

            if (!IsReferenceLinkDefinitionStarter(lines, index, options)) {
                return false;
            }

            return index == paragraphStartIndex || CanReferenceDefinitionResolveOpenShortcutParagraph(lines, index);
        }

        private static bool EndsWithTwoSpaces(string s) {
            if (string.IsNullOrEmpty(s)) return false;
            int n = s.Length - 1;
            int count = 0;
            while (n >= 0 && s[n] == ' ') { count++; n--; if (count >= 2) return true; }
            return false;
        }

        private static int AdvanceSourceColumn(int startColumn, string? text, int endExclusive) {
            var column = Math.Max(1, startColumn);
            var boundedEnd = Math.Max(0, Math.Min(endExclusive, text?.Length ?? 0));
            for (var i = 0; i < boundedEnd; i++) {
                column = MarkdownSourceColumns.AdvanceColumn(column, text![i]);
            }

            return column;
        }
    }

    private static bool IsQuoteStarter(string line) {
        if (string.IsNullOrEmpty(line)) return false;
        if (CountLeadingIndentColumns(line) > 3) return false;
        var quoteMarkerIndex = GetFirstNonWhitespaceIndex(line);
        return quoteMarkerIndex < line.Length && line[quoteMarkerIndex] == '>';
    }

}
