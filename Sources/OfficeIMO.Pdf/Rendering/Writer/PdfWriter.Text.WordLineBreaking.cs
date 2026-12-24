namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>The runs that hold the start and the end of the last word, or -1 when something other than text ends the paragraph.</summary>
    private static (int Start, int End) FindFinalWordRuns(IReadOnlyList<PdfTextRun> runs) {
        int end = runs.Count - 1;
        while (end >= 0 && runs[end].InlineElement == null && string.IsNullOrWhiteSpace(runs[end].Text)) end--;
        if (end < 0 || runs[end].InlineElement != null) return (-1, -1);
        int start = end;
        // The word goes on into the run before for as long as nothing in this one ends it.
        while (start > 0 && runs[start - 1].InlineElement == null &&
            (start == end ? runs[start].Text.TrimEnd() : runs[start].Text ?? string.Empty).IndexOfAny(TokenSplitChars) < 0) start--;
        return (start, end);
    }

    /// <summary>
    /// Word does not end a line at an ordinary space that follows a no-break space, so the word goes on past it to
    /// <paramref name="separator"/>'s next one.
    /// </summary>
    private static int SkipSpacesAfterNoBreakSpace(string text, int separator) {
        while (separator > 0 && text[separator] == ' ' && text[separator - 1] == '\u00A0') {
            int next = separator + 1;
            while (next < text.Length && text[next] == ' ') next++;
            if (next == text.Length || text[next] is '\t' or '\n') return separator;
            separator = text.IndexOfAny(TokenSplitChars, next);
        }
        return separator;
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
