namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>The runs that hold the start and the end of the last word, or -1 when something other than text ends the paragraph.</summary>
    private static (int Start, int End) FindFinalWordRuns(IReadOnlyList<PdfTextRun> runs, (char Before, char After)[]? neighbors) {
        int end = runs.Count - 1;
        while (end >= 0 && runs[end].InlineElement == null && string.IsNullOrWhiteSpace(runs[end].Text)) end--;
        if (end < 0 || runs[end].InlineElement != null) return (-1, -1);
        int start = end;
        // The word goes on into the run before for as long as nothing in this one ends it.
        while (start > 0 && runs[start - 1].InlineElement == null &&
            FindWordSeparator(start == end ? runs[start].Text.TrimEnd() : runs[start].Text ?? string.Empty, 0, neighbors?[start]) < 0) start--;
        return (start, end);
    }

    /// <summary>
    /// The characters around the spaces that each run starts and ends with, which can lie in other runs, or null when the text
    /// has no no-break space. Something other than text counts as a tab.
    /// </summary>
    private static (char Before, char After)[]? FindNoBreakSpaceNeighbors(IReadOnlyList<PdfTextRun> runs) {
        if (!runs.Any(run => run.InlineElement == null && run.Text?.IndexOf('\u00A0') >= 0)) return null;
        var neighbors = new (char Before, char After)[runs.Count];
        char before = '\t', after = '\t';
        for (int index = 0; index < runs.Count; index++) {
            neighbors[index].Before = before;
            string? text = runs[index].InlineElement == null ? runs[index].Text?.TrimEnd(' ') : "\t";
            if (!string.IsNullOrEmpty(text)) before = text![text.Length - 1];
        }
        for (int index = runs.Count - 1; index >= 0; index--) {
            neighbors[index].After = after;
            string? text = runs[index].InlineElement == null ? runs[index].Text?.TrimStart(' ') : "\t";
            if (!string.IsNullOrEmpty(text)) after = text![0];
        }
        return neighbors;
    }

    /// <summary>
    /// The character that ends the word at <paramref name="start"/>, or -1 when it goes on to the end of the run. Word does not end
    /// a line at ordinary spaces that follow a no-break space, so the word goes on past them, also where they lie in several runs.
    /// </summary>
    private static int FindWordSeparator(string text, int start, (char Before, char After)? neighbors) {
        int separator = text.IndexOfAny(TokenSplitChars, start);
        if (neighbors is not { } around) return separator;
        while (separator >= 0 && text[separator] == ' ') {
            char before = separator == 0 ? around.Before : text[separator - 1];
            // The first of several spaces already ended the word.
            if (before == ' ') return separator;
            int next = separator + 1;
            while (next < text.Length && text[next] == ' ') next++;
            if (!KeepsSpacesTogether(before, next < text.Length ? text[next] : around.After)) return separator;
            if (next == text.Length) return -1;
            separator = text.IndexOfAny(TokenSplitChars, next);
        }
        return separator;
    }

    /// <summary>Whether a line cannot end at the ordinary spaces between two characters.</summary>
    private static bool KeepsSpacesTogether(char before, char after) =>
        before == '\u00A0' && after is not ('\t' or '\n' or '\r');

    /// <summary>Whether the word goes on into the next run although this run ends in spaces.</summary>
    private static bool KeepsSpacesTogether(char runBefore, string run, char after) {
        string text = run.TrimEnd(' ');
        return KeepsSpacesTogether(text.Length == 0 ? runBefore : text[text.Length - 1], after);
    }

    private static bool IsWhiteSpaceFrom(string text, int start) {
        for (int index = start; index < text.Length; index++)
            if (!char.IsWhiteSpace(text[index])) return false;
        return true;
    }

    /// <summary>Whether only spaces follow the word read up to <paramref name="next"/>, which may end in a later run.</summary>
    private static bool IsFinalWord((int Start, int End) finalWordRuns, int run, string text, int next, bool continues) =>
        run >= finalWordRuns.End ? finalWordRuns.End >= 0 && IsWhiteSpaceFrom(text, next)
            : continues && run >= finalWordRuns.Start;

    /// <summary>
    /// Chooses between a legal expanded prefix and a feasible compressed whole-word candidate
    /// in the same fixed frame. Uses the actual preferred source-space resources, excluding
    /// the request-sized residual expansion tier. Does not measure, shape or consume runs.
    /// </summary>
    private static bool PreferWordExpansionBreak(IReadOnlyList<RichSeg> preceding,
        double candidateCapacity, double precedingNaturalWidth, double candidateNaturalWidth,
        double availableWidth) {
        if (!preceding.Any(segment => segment.Text.Length > 0)) return false;
        double preferred = 0D;
        for (int index = WordCompressionStart(preceding); index < preceding.Count; index++)
            preferred += WordPreferredExpansionCapacity(preceding[index]);
        return PreferExpansion(availableWidth - precedingNaturalWidth, preferred, candidateNaturalWidth - availableWidth, candidateCapacity);
    }

    private static bool PreferExpansion(double expansion, double preferred, double compression, double capacity) {
        if (!IsFiniteWordBreakMetric(expansion) || !IsFiniteWordBreakMetric(compression) || compression <= 0D) return false;
        // A line that is full, or already compressed, takes no further word.
        if (expansion <= 0D) return true;
        if (!IsFiniteWordBreakMetric(preferred) || !IsFiniteWordBreakMetric(capacity) ||
            preferred <= 0D || capacity <= 0D) return false;

        double expansionFraction = expansion / preferred;
        double compressionFraction = compression / capacity;
        return IsFiniteWordBreakMetric(expansionFraction) && IsFiniteWordBreakMetric(compressionFraction) &&
            expansionFraction <= compressionFraction;
    }

    private static bool IsFiniteWordBreakMetric(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
}
