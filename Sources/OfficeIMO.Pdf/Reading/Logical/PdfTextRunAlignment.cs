namespace OfficeIMO.Pdf;

/// <summary>Finds the characters of source runs in the text that was joined from their lines.</summary>
internal static class PdfTextRunAlignment {
    // A run may be found this many characters after the previous one; paragraph text can drop a hyphen or mark
    // between runs, but a larger jump means the run is not where the paragraph text is being read.
    private const int MaximumAlignmentSkip = 2;

    // A source run and the index in the rendered text of each of its characters (-1 for whitespace).
    internal readonly struct AlignedSpan {
        internal AlignedSpan(PdfTextSpan span, int[] textIndexes) {
            Span = span;
            TextIndexes = textIndexes;
        }

        internal PdfTextSpan Span { get; }
        internal int[] TextIndexes { get; }
    }

    // Walks the runs in line order and finds each one in the text after the previous run, ignoring whitespace
    // differences, so every painted character maps to its own occurrence in the rendered text.
    internal static List<AlignedSpan> AlignRuns(string text, IReadOnlyList<PdfLogicalTextBlock> lines) {
        var result = new List<AlignedSpan>();
        int cursor = 0;
        foreach (PdfLogicalTextBlock line in lines) {
            foreach (PdfTextSpan span in line.Spans) {
                if (string.IsNullOrEmpty(span.Text)) continue;
                int first = 0;
                if (!TryFindRun(span.Text, out int index, out int end)) {
                    // The text of a list item leaves out the marker, which can be drawn with the first words.
                    first = cursor == 0 ? span.Text.Length - span.Text.TrimStart().Length : -1;
                    while (first >= 0 && first < span.Text.Length && !char.IsWhiteSpace(span.Text[first])) first++;
                    if (first < 0 || first == span.Text.Length || !TryFindRun(span.Text.Substring(first), out index, out end) || index > 0) continue;
                }
                var indexes = new int[span.Text.Length];
                int target = index;
                for (int source = 0; source < span.Text.Length; source++) {
                    if (source < first || char.IsWhiteSpace(span.Text[source])) {
                        indexes[source] = -1;
                        continue;
                    }
                    while (target < end && char.IsWhiteSpace(text[target])) target++;
                    indexes[source] = target < end ? target++ : -1;
                }
                result.Add(new AlignedSpan(span, indexes));
                cursor = end;
            }
        }
        return result;

        bool TryFindRun(string value, out int index, out int end) {
            if (TryFind(value, out index, out end)) return true;
            // The hyphen of a word broken over two lines is left out of the joined text.
            string word = value.TrimEnd();
            return word.Length > 1 && word[word.Length - 1] is '-' or '\u00AD' or '\u2010' && TryFind(word.Substring(0, word.Length - 1), out index, out end);
        }

        bool TryFind(string value, out int index, out int end) =>
            PdfLogicalTextBlock.TryFindNormalizedSpan(text, value, cursor, out index, out end) &&
            CountNonWhitespace(text, cursor, index) <= MaximumAlignmentSkip;
    }

    private static int CountNonWhitespace(string text, int start, int end) {
        int count = 0;
        for (int index = start; index < end; index++) {
            if (!char.IsWhiteSpace(text[index])) count++;
        }
        return count;
    }
}
