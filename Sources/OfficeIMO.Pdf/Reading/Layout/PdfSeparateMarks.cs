using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Puts the marks of Hebrew and Arabic text back on their letters. Producers place such a mark as a run of its own, above or
/// below the line, so by its place it would be read as another line or as the mark of the letter beside it.
/// </summary>
internal static class PdfSeparateMarks {
    /// <summary>Returns the runs with each separate mark added to the run of its letter, or the same list when there are none.</summary>
    internal static IReadOnlyList<PdfTextSpan> Attach(IReadOnlyList<PdfTextSpan> runs, Action<long>? consumeWork = null) {
        List<(int Start, int End, bool Previous, bool Next, int Before, int After)>? groups = null;
        for (int index = 0; index < runs.Count; index++) {
            if (!IsMark(runs[index])) continue;
            // Only the letters around all these marks can hold them, whatever font each mark has.
            int before = index - 1, after = index + 1;
            while (after < runs.Count && IsMark(runs[after])) after++;
            for (int start = index, end; start < after; start = end) {
                (bool previous, bool next) = FindHolders(start);
                for (end = start + 1; end < after && runs[end].FontResource == runs[start].FontResource; end++) {
                    (bool holdsPrevious, bool holdsNext) = FindHolders(end);
                    // Marks that stand apart, or at places that no single letter covers, belong to different ones.
                    if (!StandTogether(runs[end - 1], runs[end]) || !(previous && holdsPrevious) && !(next && holdsNext)) break;
                    previous &= holdsPrevious;
                    next &= holdsNext;
                }
                if (previous || next) (groups ??= new()).Add((start, end, previous, next, before, after));
            }
            index = after - 1;

            (bool Previous, bool Next) FindHolders(int mark) => (before >= 0 && CanHold(runs[before], runs[mark], atStart: false),
                after < runs.Count && CanHold(runs[after], runs[mark], atStart: true));
        }
        if (groups is null) return runs;
        consumeWork?.Invoke(runs.Count);

        // Shaping engines paint the marks before their letter, because they reverse the whole word, and other writers after
        // it. Between two letters both are possible, so a mark at either end of a word tells for the others of its font.
        var order = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach ((int start, int end, bool previous, bool next, _, _) in groups) {
            if (previous == next) continue;
            order.TryGetValue(runs[start].FontResource, out int votes);
            order[runs[start].FontResource] = votes + (next ? 1 : -1);
        }

        var result = new PdfTextSpan?[runs.Count];
        for (int index = 0; index < result.Length; index++) result[index] = runs[index];
        // The marks on one side of a letter follow each other, so they are added to it together.
        var marks = new StringBuilder();
        (int Letter, bool AtStart, bool LeadingSpace, bool TrailingSpace) holder = (-1, false, false, false);
        foreach ((int start, int end, bool previous, bool next, int before, int after) in groups) {
            bool joinsNext = next && (!previous || !ReadsFromPrevious(runs, before, after) &&
                !(order.TryGetValue(runs[start].FontResource, out int votes) && votes < 0));
            int letter = joinsNext ? after : before;
            if (letter != holder.Letter || joinsNext != holder.AtStart) {
                AddMarks();
                holder = (letter, joinsNext, false, false);
            }
            holder.LeadingSpace |= joinsNext && runs[start].LogicalLeadingSpace;
            holder.TrailingSpace |= !joinsNext && runs[end - 1].LogicalTrailingSpace;
            for (int index = start; index < end; index++) {
                marks.Append(PdfTextDirectionAnalysis.NormalizeArabicForms(runs[index].Text).Trim());
                result[index] = null;
            }
        }
        AddMarks();
        return Array.AsReadOnly(result.Where(static run => run is not null).ToArray())!;

        void AddMarks() {
            if (marks.Length == 0) return;
            result[holder.Letter] = result[holder.Letter]!.WithMarks(marks.ToString(), holder.AtStart, holder.LeadingSpace, holder.TrailingSpace);
            marks.Clear();
        }
    }

    // Letters that follow one another from right to left are painted in reading order, where the marks come after their letter.
    private static bool ReadsFromPrevious(IReadOnlyList<PdfTextSpan> runs, int previous, int next) {
        var coordinates = new PdfTextBaselineCoordinates(runs[previous].RotationDegrees);
        return coordinates.Along(runs[next]) < coordinates.Along(runs[previous]);
    }

    private static bool StandTogether(PdfTextSpan first, PdfTextSpan second) {
        var coordinates = new PdfTextBaselineCoordinates(first.RotationDegrees);
        return Math.Abs(coordinates.Along(first) - coordinates.Along(second)) <= first.PageFontSize * 0.3D;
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
