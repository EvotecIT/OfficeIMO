namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    private readonly struct ParagraphInlinePreserveRange {
        public ParagraphInlinePreserveRange(int contentStart, int contentEnd) {
            ContentStart = contentStart;
            ContentEnd = contentEnd;
        }

        public int ContentStart { get; }
        public int ContentEnd { get; }

        public bool ContainsOffset(int offset) =>
            offset >= ContentStart && offset < ContentEnd;
    }

    private static bool[] FindParagraphLineBreaksInsideMatchedInlinePreserveSpans(IReadOnlyList<string> lines, MarkdownLoadOptions options) {
        if (lines == null || lines.Count <= 1) {
            return Array.Empty<bool>();
        }

        bool containsCandidateDelimiter = false;
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            string line = lines[lineIndex] ?? string.Empty;
            if (line.IndexOf('`') >= 0 || line.IndexOf('<') >= 0) {
                containsCandidateDelimiter = true;
                break;
            }
        }
        if (!containsCandidateDelimiter) {
            return Array.Empty<bool>();
        }

        var text = string.Join("\n", lines);
        var ranges = FindMatchedCodeSpanRanges(text);
        if (options?.InlineHtml == true) {
            ranges.AddRange(FindMatchedRawInlineHtmlTagRanges(text));
        }

        if (ranges.Count == 0) {
            return Array.Empty<bool>();
        }

        var result = new bool[lines.Count - 1];
        var offset = 0;
        for (var lineIndex = 0; lineIndex < lines.Count - 1; lineIndex++) {
            offset += lines[lineIndex]?.Length ?? 0;
            result[lineIndex] = AnyRangeContains(ranges, offset);
            offset++;
        }

        return result;
    }

    private static bool[] FindSourceLineBreaksInsideMatchedInlinePreserveSpans(List<MarkdownSourceLineSlice> lines, MarkdownLoadOptions options) {
        for (int i = 0; i < lines.Count; i++) {
            if (lines[i].Text.IndexOf('`') < 0 && lines[i].Text.IndexOf('<') < 0) {
                continue;
            }

            var plainLines = new List<string>(lines.Count);
            for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
                plainLines.Add(lines[lineIndex].Text);
            }

            return FindParagraphLineBreaksInsideMatchedInlinePreserveSpans(plainLines, options);
        }

        return Array.Empty<bool>();
    }

    /// <summary>
    /// Whether every code span that opens in text[start..end) also closes there, so none can hold the
    /// line ending. Pairs runs as <see cref="FindMatchedCodeSpanRanges"/> does.
    /// </summary>
    private static bool ClosesCodeSpans(string text, int start, int end, bool hasHtmlDelimiter) {
        int opening = text.IndexOf('`', start, end - start);
        int textStart = start;
        while (opening >= 0) {
            // An escaped backtick opens nothing, so what follows may be a tag after all.
            if (hasHtmlDelimiter && (text.IndexOf('<', textStart, opening - textStart) >= 0
                || (opening > start && text[opening - 1] == '\\'))) {
                return false;
            }

            int length = CountBacktickRun(text, opening);
            int search = opening + length;
            while (true) {
                int closing = search < end ? text.IndexOf('`', search, end - search) : -1;
                if (closing < 0) {
                    return false;
                }

                int closingLength = CountBacktickRun(text, closing);
                search = closing + closingLength;
                if (closingLength == length) {
                    break;
                }
            }

            textStart = search;
            opening = search < end ? text.IndexOf('`', search, end - search) : -1;
        }

        return !hasHtmlDelimiter || text.IndexOf('<', textStart, end - textStart) < 0;
    }

    private static bool AnyRangeContains(List<ParagraphInlinePreserveRange> ranges, int offset) {
        for (int index = 0; index < ranges.Count; index++) {
            if (ranges[index].ContainsOffset(offset)) {
                return true;
            }
        }

        return false;
    }

    private static bool StartsWithRawInlineHtml(string line) {
        // Most lines do not start with '<'; answer those before trimming a copy.
        int first = 0;
        while (line != null && first < line.Length && line[first] is ' ' or '\t') {
            first++;
        }

        if (line == null || first >= line.Length || line[first] != '<') {
            return false;
        }

        var text = first == 0 ? line : line.Substring(first);
        return text.Length > 0 && text[0] == '<' &&
            (TryGetRawInlineHtmlConstructEnd(text, 0, out _) ||
             HtmlBlockParser.TryParseHtmlTag(text, out _, out _, out _));
    }

    private static List<ParagraphInlinePreserveRange> FindMatchedCodeSpanRanges(string text) {
        var ranges = new List<ParagraphInlinePreserveRange>();
        for (var position = 0; position < text.Length;) {
            if (text[position] == '\\' && position + 1 < text.Length) {
                // An escaped backtick does not open a code span.
                position += 2;
                continue;
            }

            if (text[position] != '`') {
                position++;
                continue;
            }

            var openingStart = position;
            var fenceLength = CountBacktickRun(text, position);
            var search = openingStart + fenceLength;
            var closingStart = -1;
            while (search < text.Length) {
                if (text[search] != '`') {
                    search++;
                    continue;
                }

                var candidateLength = CountBacktickRun(text, search);
                if (candidateLength == fenceLength) {
                    closingStart = search;
                    break;
                }

                search += candidateLength;
            }

            if (closingStart < 0) {
                position = openingStart + fenceLength;
                continue;
            }

            ranges.Add(new ParagraphInlinePreserveRange(openingStart + fenceLength, closingStart));
            position = closingStart + fenceLength;
        }

        return ranges;
    }

    private static List<ParagraphInlinePreserveRange> FindMatchedRawInlineHtmlTagRanges(string text) {
        var ranges = new List<ParagraphInlinePreserveRange>();
        for (int position = 0; position < text.Length;) {
            int tagStart = text.IndexOf('<', position);
            if (tagStart < 0) {
                break;
            }

            if (TryGetRawInlineHtmlConstructEnd(text, tagStart, out int constructEnd)) {
                ranges.Add(new ParagraphInlinePreserveRange(tagStart + 1, constructEnd));
                position = constructEnd;
                continue;
            }

            if (!HtmlBlockParser.TryParseHtmlTag(text, tagStart, out _, out _, out int endIndex)) {
                position = tagStart + 1;
                continue;
            }

            ranges.Add(new ParagraphInlinePreserveRange(tagStart + 1, endIndex));
            position = endIndex + 1;
        }

        return ranges;
    }

    private static bool TryGetRawInlineHtmlConstructEnd(string text, int start, out int endExclusive) {
        endExclusive = 0;
        string? closing = null;
        int contentStart = start;
        // Prefix checks: searching the rest of the text from every '<' made long texts quadratic.
        if (StartsWithOrdinal(text, start, "<!--")) {
            closing = "-->";
            contentStart += 4;
        } else if (StartsWithOrdinal(text, start, "<?")) {
            closing = "?>";
            contentStart += 2;
        } else if (StartsWithOrdinal(text, start, "<![CDATA[")) {
            closing = "]]>";
            contentStart += 9;
        } else if (StartsWithOrdinal(text, start, "<!")
                   && start + 2 < text.Length
                   && char.IsUpper(text[start + 2])) {
            closing = ">";
            contentStart += 2;
        }

        if (closing == null) {
            return false;
        }

        int closingStart = text.IndexOf(closing, contentStart, StringComparison.Ordinal);
        if (closingStart < 0) {
            return false;
        }

        endExclusive = closingStart + closing.Length;
        return true;
    }

    private static int CountBacktickRun(string text, int start) {
        var length = 0;
        while (start + length < text.Length && text[start + length] == '`') {
            length++;
        }

        return length;
    }
}
