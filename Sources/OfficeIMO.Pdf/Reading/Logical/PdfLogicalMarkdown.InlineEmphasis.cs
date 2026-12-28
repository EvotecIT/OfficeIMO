namespace OfficeIMO.Pdf;

public static partial class PdfLogicalMarkdownExtensions {
    private static List<(int Start, int End, string Marker)>? GetInlineEmphasis(
        string text, IReadOnlyList<PdfLogicalTextBlock> lines, IReadOnlyList<PdfLogicalTextRun>? bodyRuns) {
        List<PdfLogicalInlineSegment>? segments = PdfLogicalInlineText.SegmentAligned(text, lines, bodyRuns);
        if (segments is null) return null;

        List<(int Start, int End, string Marker)>? emphasis = null;
        int offset = 0;
        foreach (PdfLogicalInlineSegment segment in segments) {
            int end = offset + segment.Text.Length;
            string? marker = (segment.IsBold, segment.IsItalic) switch {
                (true, true) => "***",
                (true, false) => "**",
                (false, true) => "*",
                _ => null
            };
            if (marker is not null) {
                emphasis ??= new List<(int Start, int End, string Marker)>();
                int last = emphasis.Count - 1;
                if (last >= 0 && emphasis[last].End == offset && emphasis[last].Marker == marker) {
                    emphasis[last] = (emphasis[last].Start, end, marker);
                } else {
                    emphasis.Add((offset, end, marker));
                }
            }
            offset = end;
        }
        return emphasis;
    }

    private static void AppendInlineEmphasis(StringBuilder builder, string text, int start, int end,
        List<(int Start, int End, string Marker)>? emphasis, ref int index, bool hasTildePair,
        ReplacementCursor? replacements) {
        List<(int Start, int End, int Width)>? spans = null;
        if (emphasis is not null) {
            while (index < emphasis.Count && emphasis[index].Start < end) {
                var span = emphasis[index];
                int first = Math.Max(start, span.Start);
                int last = Math.Min(end, span.End);
                while (first < last && char.IsWhiteSpace(text[first])) first++;
                while (last > first && char.IsWhiteSpace(text[last - 1])) last--;
                if (last > first) {
                    spans ??= new List<(int Start, int End, int Width)>();
                    spans.Add((first, last, span.Marker.Length));
                }
                if (span.End > end) break;
                index++;
            }
        }
        if (spans is not null) {
            int rangeStart = start;
            for (int groupStart = 0; groupStart < spans.Count;) {
                int next = groupStart + 1;
                while (next < spans.Count && spans[next - 1].End == spans[next].Start) next++;

                // Adjacent spans see each other's delimiter as punctuation. Only the outer edges see plain text.
                int first = groupStart;
                while (first < next && !CanOpenEmphasis(text, spans[first].Start, rangeStart)) first++;

                char marker = '*';
                int groupEnd = next;
                for (; groupEnd > first; groupEnd--) {
                    int right = spans[groupEnd - 1].End;
                    if (!CanCloseEmphasis(text, right, end)) continue;
                    if ((groupEnd - first) % 2 != 0 || right == end || IsWhiteSpaceOrMarkdownPunctuation(text, right)) break;

                    // Underscores cannot delimit intraword emphasis. Try them on the left before shortening the group.
                    int left = spans[first].Start;
                    if (left == rangeStart || IsWhiteSpaceOrMarkdownPunctuation(text, left - 1)) {
                        marker = '_';
                        break;
                    }
                }

                for (int i = first; i < groupEnd; i++) {
                    var span = spans[i];
                    AppendEscaped(builder, text, start, span.Start, hasTildePair, replacements);
                    builder.Append(marker, span.Width);
                    AppendEscaped(builder, text, span.Start, span.End, hasTildePair, replacements);
                    builder.Append(marker, span.Width);
                    start = span.End;
                    marker = marker == '*' ? '_' : '*';
                }
                groupStart = next;
            }
        }
        AppendEscaped(builder, text, start, end, hasTildePair, replacements);
    }

    private static bool IsWhiteSpaceOrMarkdownPunctuation(string text, int index) =>
        char.IsWhiteSpace(text[index]) || IsMarkdownPunctuation(text, index);

    // A delimiter next to punctuation cannot open or close against an adjacent word.
    private static bool CanOpenEmphasis(string text, int first, int rangeStart) =>
        first == rangeStart || !IsMarkdownPunctuation(text, first) || IsWhiteSpaceOrMarkdownPunctuation(text, first - 1);

    private static bool CanCloseEmphasis(string text, int last, int rangeEnd) =>
        last == rangeEnd || !IsMarkdownPunctuation(text, last - 1) || IsWhiteSpaceOrMarkdownPunctuation(text, last);

    private static bool IsMarkdownPunctuation(string text, int index) {
        // A boundary examined from the right can point to the second code unit of a supplementary character.
        if (index > 0 && char.IsLowSurrogate(text[index]) && char.IsHighSurrogate(text[index - 1])) index--;
        return char.IsPunctuation(text, index) || char.IsSymbol(text, index);
    }
}
