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
        List<(int Start, int End, string Marker)>? emphasis, ref int index) {
        int rangeStart = start;
        int lastDelimiter = -1;
        if (emphasis is not null) {
            while (index < emphasis.Count && emphasis[index].Start < end) {
                var span = emphasis[index];
                int first = Math.Max(start, span.Start);
                int last = Math.Min(end, span.End);
                while (first < last && char.IsWhiteSpace(text[first])) first++;
                while (last > first && char.IsWhiteSpace(text[last - 1])) last--;
                if (last > first && first != lastDelimiter && CanDelimitEmphasis(text, first, last, rangeStart, end)) {
                    AppendEscaped(builder, text, start, first);
                    builder.Append(span.Marker);
                    AppendEscaped(builder, text, first, last);
                    builder.Append(span.Marker);
                    lastDelimiter = last;
                    start = last;
                }
                if (span.End > end) break;
                index++;
            }
        }
        AppendEscaped(builder, text, start, end);
    }

    private static bool CanDelimitEmphasis(string text, int first, int last, int rangeStart, int rangeEnd) {
        // A delimiter next to punctuation cannot open or close against an adjacent word.
        return (first == rangeStart || !IsMarkdownPunctuation(text[first]) ||
                char.IsWhiteSpace(text[first - 1]) || IsMarkdownPunctuation(text[first - 1])) &&
               (last == rangeEnd || !IsMarkdownPunctuation(text[last - 1]) ||
                char.IsWhiteSpace(text[last]) || IsMarkdownPunctuation(text[last]));
    }

    private static bool IsMarkdownPunctuation(char value) => char.IsPunctuation(value) || char.IsSymbol(value);
}
