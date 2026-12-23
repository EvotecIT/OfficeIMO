namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>The run that holds the end of the last word, or -1 when something other than text ends the paragraph.</summary>
    private static int FindFinalWordRun(IReadOnlyList<PdfTextRun> runs) {
        for (int index = runs.Count - 1; index >= 0; index--) {
            if (runs[index].InlineElement != null) return -1;
            if (!string.IsNullOrWhiteSpace(runs[index].Text)) return index;
        }
        return -1;
    }

    private static bool IsWhiteSpaceFrom(string text, int start) {
        for (int index = start; index < text.Length; index++)
            if (!char.IsWhiteSpace(text[index])) return false;
        return true;
    }

    /// <summary>Whether only spaces follow the word read up to <paramref name="next"/>, which may end in the next run.</summary>
    private static bool IsFinalWord(IReadOnlyList<PdfTextRun> runs, int finalWordRun, int run, string text, int next, bool continues) =>
        run >= finalWordRun ? finalWordRun >= 0 && IsWhiteSpaceFrom(text, next)
            : continues && run + 1 == finalWordRun && runs[finalWordRun].Text.TrimEnd().IndexOfAny(TokenSplitChars) < 0;

    /// <summary>
    /// Chooses between a legal expanded prefix and a feasible compressed whole-word candidate
    /// in the same fixed frame. Uses the actual preferred source-space resources, excluding
    /// the request-sized residual expansion tier. Does not measure, shape or consume runs.
    /// </summary>
    private static bool PreferWordExpansionBreak(IReadOnlyList<RichSeg> preceding,
        double candidateCapacity, double precedingNaturalWidth, double candidateNaturalWidth,
        double availableWidth) {
        double expansion = availableWidth - precedingNaturalWidth;
        double compression = candidateNaturalWidth - availableWidth;
        if (!IsFiniteWordBreakMetric(expansion) || !IsFiniteWordBreakMetric(compression) ||
            compression <= 0D || !preceding.Any(segment => segment.Text.Length > 0))
            return false;
        // A line that is full, or already compressed, takes no further word.
        if (expansion <= 0D) return true;

        double preferred = 0D;
        for (int index = WordCompressionStart(preceding); index < preceding.Count; index++)
            preferred += WordPreferredExpansionCapacity(preceding[index]);
        double capacity = candidateCapacity;
        if (!IsFiniteWordBreakMetric(preferred) || !IsFiniteWordBreakMetric(capacity) ||
            preferred <= 0D || capacity <= 0D) return false;

        double expansionFraction = expansion / preferred;
        double compressionFraction = compression / capacity;
        return IsFiniteWordBreakMetric(expansionFraction) && IsFiniteWordBreakMetric(compressionFraction) &&
            expansionFraction <= compressionFraction;
    }

    private static bool IsFiniteWordBreakMetric(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
}
