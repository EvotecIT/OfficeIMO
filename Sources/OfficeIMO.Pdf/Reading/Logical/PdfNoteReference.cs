using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>A mark in the text that leads to a footnote, as the characters of the runs it stands in.</summary>
internal sealed class PdfNoteReference {
    /// <summary>A mark made of whole runs.</summary>
    internal PdfNoteReference(IEnumerable<PdfTextSpan> runs) : this(runs.Select(static run => (run, 0, run.Text.Length)).ToArray()) { }

    /// <summary>A mark made of parts of runs, as in "costs*" or with digits in several runs that hold other marks too.</summary>
    internal PdfNoteReference(IReadOnlyList<(PdfTextSpan Run, int Start, int Length)> pieces) {
        Pieces = pieces;
        IsWhole = pieces.All(static piece => IsBlank(piece.Run.Text, 0, piece.Start) && IsBlank(piece.Run.Text, piece.Start + piece.Length, piece.Run.Text.Length));
        Text = string.Concat(pieces.OrderBy(static piece => piece.Run.X).Select(static piece => piece.Run.Text.Substring(piece.Start, piece.Length))).Trim();

        static bool IsBlank(string text, int start, int end) {
            while (start < end && char.IsWhiteSpace(text[start])) start++;
            return start >= end;
        }
    }

    internal IReadOnlyList<(PdfTextSpan Run, int Start, int Length)> Pieces { get; }
    /// <summary>The runs of the mark hold nothing else.</summary>
    internal bool IsWhole { get; }
    internal string Text { get; }

    /// <summary>The line the mark stands on, or nothing when it is in none of them.</summary>
    internal PdfLogicalTextBlock? FindLine(IReadOnlyList<PdfLogicalTextBlock> lines) {
        PdfTextSpan run = Pieces.First(static piece => !string.IsNullOrWhiteSpace(piece.Run.Text)).Run;
        return lines.FirstOrDefault(line => line.Spans.Contains(run));
    }

    /// <summary>Finds the mark in a text joined from these lines; a mark that is not one piece of the text is not found.</summary>
    internal bool TryLocate(string text, IReadOnlyList<PdfLogicalTextBlock> lines, IReadOnlyList<PdfTextRunAlignment.AlignedSpan> aligned, out int start, out int end) {
        start = end = -1;
        if (FindLine(lines) is not { } line) return false;
        if (lines.Any(ReadsRightToLeft) && TryLocateRightToLeft(line, out start, out end)) {
            if (FindLineStart(text, lines, line) is int lineStart) {
                start += lineStart;
                end += lineStart;
                return true;
            }
        }
        int first = int.MaxValue, last = -1, length = 0;
        foreach ((PdfTextSpan run, int from, int count) in Pieces) {
            int[]? indexes = aligned.FirstOrDefault(candidate => ReferenceEquals(candidate.Span, run)).TextIndexes;
            for (int index = from; index < from + count; index++) {
                if (char.IsWhiteSpace(run.Text[index])) continue;
                if (indexes is null || indexes[index] < 0) return false;
                first = Math.Min(first, indexes[index]);
                last = Math.Max(last, indexes[index]);
                length++;
            }
        }
        // The pieces of a mark follow each other without other text between them.
        if (length == 0 || CountCharacters(text, first, last + 1) != length) return false;
        start = first;
        end = last + 1;
        return true;
    }

    /// <summary>Finds where a mark that was read as a line of its own belongs in the text with the line it stands on.</summary>
    internal static bool TryPlace(PdfLogicalTextBlock mark, PdfLogicalTextBlock line, IReadOnlyList<PdfTextRunAlignment.AlignedSpan> aligned, out int offset) {
        bool rightToLeft = ReadsRightToLeft(line);
        int before = -1, first = int.MaxValue;
        foreach (PdfTextRunAlignment.AlignedSpan run in aligned) {
            int last = run.TextIndexes.Max();
            if (last < 0 || !line.Spans.Contains(run.Span)) continue;
            first = Math.Min(first, run.TextIndexes.Where(static position => position >= 0).Min());
            double center = run.Span.X + run.Span.Advance * 0.5D;
            if (rightToLeft ? center > mark.XEnd : center < mark.XStart) before = Math.Max(before, last + 1);
        }
        offset = before >= 0 ? before : first;
        return offset != int.MaxValue;
    }

    /// <summary>
    /// Finds the mark in a line of a text that reads from right to left. The runs of such a line can hold their letters in the
    /// order they are painted, so the mark is found by the number of characters that are read before it.
    /// </summary>
    private bool TryLocateRightToLeft(PdfLogicalTextBlock line, out int start, out int end) {
        start = end = -1;
        string text = line.Text;
        double center = Pieces.Average(static piece => piece.Run.X + piece.Run.Advance * 0.5D);
        int before = 0, all = 0;
        foreach (PdfTextSpan span in line.Spans) {
            int length = CountCharacters(span.Text, 0, span.Text.Length);
            all += length;
            if (!Pieces.Any(piece => ReferenceEquals(piece.Run, span)) && span.X + span.Advance * 0.5D > center) before += length;
        }
        foreach ((PdfTextSpan run, int from, int count) in Pieces) {
            before += run.VisualGlyphLengths is null ? CountCharacters(run.Text, 0, from) : CountCharacters(run.Text, from + count, run.Text.Length);
        }
        // A mark beside a number can be read on the other side of it; one that is there once needs no measuring.
        int only = Text.Length == 0 ? -1 : text.IndexOf(Text, StringComparison.Ordinal);
        bool isOnly = only >= 0 && text.IndexOf(Text, only + 1, StringComparison.Ordinal) < 0;
        // Joined letters can be read as more characters than their run holds.
        int nearest = isOnly ? int.MaxValue : 2 + Math.Abs(all - CountCharacters(text, 0, text.Length));
        for (int index = only; index >= 0; index = text.IndexOf(Text, index + 1, StringComparison.Ordinal)) {
            int after = index + Text.Length;
            if (char.IsDigit(Text[0]) && index > 0 && char.IsDigit(text[index - 1]) ||
                char.IsDigit(Text[Text.Length - 1]) && after < text.Length && char.IsDigit(text[after])) continue;
            int distance = Math.Abs(CountCharacters(text, 0, index) - before);
            if (distance >= nearest) continue;
            nearest = distance;
            start = index;
            end = after;
        }
        return start >= 0;
    }

    /// <summary>Returns where the text of a line begins. Lines follow each other in the joined text; a hyphen at the end of one can be left out.</summary>
    private static int? FindLineStart(string text, IReadOnlyList<PdfLogicalTextBlock> lines, PdfLogicalTextBlock line) {
        int cursor = 0;
        foreach (PdfLogicalTextBlock next in lines) {
            string value = next.Text.Trim();
            if (!ReferenceEquals(next, line)) value = value.TrimEnd('-', '\u00AD', '\u2010');
            int index = text.IndexOf(value, cursor, StringComparison.Ordinal);
            if (index < 0 || index > cursor + 3) return null;
            if (ReferenceEquals(next, line)) return index - (next.Text.Length - next.Text.TrimStart().Length);
            cursor = index + value.Length;
        }
        return null;
    }

    /// <summary>Tells whether most letters of a line are right-to-left; a wrapped line can start with a Latin word.</summary>
    private static bool ReadsRightToLeft(PdfLogicalTextBlock line) {
        int letters = line.Text.Count(char.IsLetter);
        return line.Text.Count(static character => char.IsLetter(character) && OfficeTextElements.IsRightToLeftScalar(character)) * 2 > letters;
    }

    private static int CountCharacters(string value, int start, int end) {
        int count = 0;
        for (int index = start; index < end; index++) {
            if (!char.IsWhiteSpace(value[index])) count++;
        }
        return count;
    }
}
