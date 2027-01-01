using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Puts the marks of Hebrew and Arabic text back on their letters. Producers place such a mark as a run of its own, above or
/// below the line, so by its place it would be read as another line or as the mark of the letter beside it.
/// </summary>
internal static class PdfSeparateMarks {
    /// <summary>Returns the runs with each separate mark added to the run of its letter, or the same list when there are none.</summary>
    internal static IReadOnlyList<PdfTextSpan> Attach(IReadOnlyList<PdfTextSpan> runs, Action<long>? consumeWork = null) {
        List<(int Start, int End, bool Previous, bool Next)>? groups = null;
        for (int index = 0; index < runs.Count; index++) {
            if (!IsMark(runs[index])) continue;
            int end = index + 1;
            while (end < runs.Count && IsMark(runs[end]) && runs[end].FontResource == runs[index].FontResource) end++;
            bool previous = index > 0 && CanHold(runs[index - 1], runs[index], atStart: false);
            bool next = end < runs.Count && CanHold(runs[end], runs[index], atStart: true);
            if (previous || next) (groups ??= new()).Add((index, end, previous, next));
            index = end - 1;
        }
        if (groups is null) return runs;
        consumeWork?.Invoke(runs.Count);

        // Shaping engines paint the marks before their letter, because they reverse the whole word, and other writers after
        // it. Between two letters both are possible, so a mark at either end of a word tells for the others of its font.
        var order = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach ((int start, int end, bool previous, bool next) in groups) {
            if (previous == next) continue;
            order.TryGetValue(runs[start].FontResource, out int votes);
            order[runs[start].FontResource] = votes + (next ? 1 : -1);
        }

        var result = new PdfTextSpan?[runs.Count];
        for (int index = 0; index < result.Length; index++) result[index] = runs[index];
        foreach ((int start, int end, bool previous, bool next) in groups) {
            bool joinsNext = next && (!previous || !ReadsFromPrevious(runs, start, end) &&
                !(order.TryGetValue(runs[start].FontResource, out int votes) && votes < 0));
            int letter = joinsNext ? end : start - 1;
            string marks = string.Concat(runs.Skip(start).Take(end - start).Select(static run => PdfTextDirectionAnalysis.NormalizeArabicForms(run.Text).Trim()));
            result[letter] = result[letter]!.WithMarks(marks, atStart: joinsNext,
                leadingSpace: joinsNext && runs[start].LogicalLeadingSpace, trailingSpace: !joinsNext && runs[end - 1].LogicalTrailingSpace);
            for (int index = start; index < end; index++) result[index] = null;
        }
        return Array.AsReadOnly(result.Where(static run => run is not null).ToArray())!;
    }

    // Letters that follow one another from right to left are painted in reading order, where the marks come after their letter.
    private static bool ReadsFromPrevious(IReadOnlyList<PdfTextSpan> runs, int start, int end) {
        var coordinates = new PdfTextBaselineCoordinates(runs[start].RotationDegrees);
        return coordinates.Along(runs[end]) < coordinates.Along(runs[start - 1]);
    }

    private static bool CanHold(PdfTextSpan letter, PdfTextSpan mark, bool atStart) {
        string text = letter.Text;
        if (text.Length == 0 || letter.HasActualText || letter.VerticalColumn is not null || Math.Abs(letter.RotationDegrees - mark.RotationDegrees) > 0.5D ||
            (atStart ? letter.LogicalLeadingSpace : letter.LogicalTrailingSpace)) return false;
        char facing = text[atStart ? 0 : text.Length - 1];
        if (!OfficeTextElements.ContainsRightToLeft(facing.ToString()) && !IsMark(facing)) return false;
        double size = Math.Max(0.01D, letter.PageFontSize);
        var coordinates = new PdfTextBaselineCoordinates(letter.RotationDegrees);
        double along = coordinates.Along(mark), start = coordinates.Along(letter);
        return Math.Abs(coordinates.Normal(mark) - coordinates.Normal(letter)) <= size * 1.2D &&
            along >= start - size * 0.5D && along <= start + Math.Max(0D, letter.Advance) + size * 0.5D;
    }

    private static bool IsMark(PdfTextSpan run) {
        if (run.Text.Length is 0 or > 4 || run.HasActualText) return false;
        string text = run.Text[0] < '\uFB50' ? run.Text : PdfTextDirectionAnalysis.NormalizeArabicForms(run.Text);
        bool mark = false;
        foreach (char character in text) {
            if (IsMark(character)) mark = true;
            else if (!char.IsWhiteSpace(character)) return false;
        }
        return mark;
    }

    private static bool IsMark(char character) => character is >= '\u0591' and <= '\u08FF' or '\uFB1E' &&
        char.GetUnicodeCategory(character) is System.Globalization.UnicodeCategory.NonSpacingMark;
}
