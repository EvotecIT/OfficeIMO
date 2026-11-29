namespace OfficeIMO.Pdf;

public static partial class PdfLogicalMarkdownExtensions {
    private static List<(int Start, int End, string Marker)>? GetInlineEmphasis(
        string text, IReadOnlyList<PdfLogicalTextBlock> lines) {
        List<(int Start, int End, string Marker)>? emphasis = null;
        int offset = 0;
        foreach (PdfLogicalInlineSegment segment in PdfLogicalInlineText.Segment(lines, Array.Empty<PdfLogicalLinkAnnotation>())) {
            int end = offset + segment.Text.Length;
            // Reflow can change the text. Use style offsets only when they still describe the logical text.
            if (end > text.Length || string.CompareOrdinal(text, offset, segment.Text, 0, segment.Text.Length) != 0) {
                return null;
            }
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
        return offset == text.Length ? emphasis : null;
    }

    private static void AppendInlineEmphasis(StringBuilder builder, string text, int start, int end,
        List<(int Start, int End, string Marker)>? emphasis, ref int index) {
        if (emphasis is not null) {
            while (index < emphasis.Count && emphasis[index].Start < end) {
                var span = emphasis[index];
                int first = Math.Max(start, span.Start);
                int last = Math.Min(end, span.End);
                while (first < last && char.IsWhiteSpace(text[first])) first++;
                while (last > first && char.IsWhiteSpace(text[last - 1])) last--;
                if (last > first) {
                    AppendEscaped(builder, text, start, first);
                    builder.Append(span.Marker);
                    AppendEscaped(builder, text, first, last);
                    builder.Append(span.Marker);
                    start = last;
                }
                if (span.End > end) break;
                index++;
            }
        }
        AppendEscaped(builder, text, start, end);
    }
}
