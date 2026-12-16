using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.PowerPoint;

/// <summary>
/// Places replacement text in a group of adjacent runs while keeping the formatting of each surviving run.
/// </summary>
internal static class PowerPointRunReplace {
    /// <summary>
    /// Finds the matches in the runs' joined text and returns their number; <paramref name="updated"/> receives the
    /// new text of each run a match touches and null for the others. A match takes the replacement in the run where it
    /// starts; later runs lose only their part of it. <paramref name="preceding"/> and <paramref name="following"/>
    /// are the text around the group, such as a field's, and count only for word boundaries.
    /// </summary>
    internal static int Plan(IReadOnlyList<string> runs, string text, string? replacement, StringComparison comparison,
        bool wholeWords, string? preceding, string? following, string?[] updated) {
        Array.Clear(updated, 0, runs.Count);
        if (runs.Count == 1) {
            int occurrences = 0;
            string result = OfficeTextSearch.Replace(runs[0], text, replacement, comparison, wholeWords, ref occurrences, preceding, following);
            if (occurrences > 0) updated[0] = result;
            return occurrences;
        }

        string original = string.Concat(runs);
        List<(int Start, int Length, string? Replacement)>? matches = null;
        int searchStart = 0;
        while (searchStart <= original.Length - text.Length) {
            int found = original.IndexOf(text, searchStart, comparison);
            if (found < 0) break;
            if (wholeWords && !OfficeTextSearch.HasWordBoundaries(original, found, text.Length, preceding, following)) {
                searchStart = found + 1;
                continue;
            }

            (matches ??= new()).Add((found, text.Length, replacement));
            searchStart = found + text.Length;
        }

        return Apply(runs, matches, updated);
    }

    /// <summary>
    /// Finds the matches of <paramref name="options"/>' literal or regular-expression search in the runs' joined text.
    /// In regular-expression mode the replacement may refer to captured groups, and empty matches are skipped.
    /// </summary>
    internal static int Plan(IReadOnlyList<string> runs, string text, string? replacement, OfficeTextSearchOptions? options,
        string? preceding, string? following, string?[] updated) {
        if (!OfficeTextSearch.IsRegularExpression(options))
            return Plan(runs, text, replacement, OfficeTextSearch.GetComparison(options), options?.WholeWords == true, preceding, following, updated);
        Array.Clear(updated, 0, runs.Count);
        bool wholeWords = options!.WholeWords;
        string original = string.Concat(runs);
        List<(int Start, int Length, string? Replacement)>? matches = null;
        foreach (Match match in OfficeTextSearch.CreateRegex(text, options, wholeWords).Matches(original)) {
            if (match.Length == 0 || (wholeWords && !OfficeTextSearch.HasWordBoundaries(original, match.Index, match.Length, preceding, following))) continue;
            (matches ??= new()).Add((match.Index, match.Length, match.Result(replacement ?? string.Empty)));
        }
        return Apply(runs, matches, updated);
    }

    /// <summary>Writes the matches, given as offsets in the joined text, into the runs they touch.</summary>
    private static int Apply(IReadOnlyList<string> runs, List<(int Start, int Length, string? Replacement)>? matches, string?[] updated) {
        if (matches == null) return 0;

        // Offsets are in the original text, and each touched run is written once.
        int match = 0;
        int runStart = 0;
        for (int index = 0; index < runs.Count; index++) {
            if (match == matches.Count) break;

            string current = runs[index];
            int runEnd = runStart + current.Length;
            if (current.Length > 0 && matches[match].Start < runEnd) {
                var builder = new StringBuilder(current.Length);
                int copied = 0;
                while (match < matches.Count && matches[match].Start < runEnd) {
                    int startInRun = matches[match].Start - runStart;
                    if (startInRun >= 0) {
                        builder.Append(current, copied, startInRun - copied);
                        builder.Append(matches[match].Replacement);
                    }

                    int endInRun = startInRun + matches[match].Length;
                    copied = Math.Min(endInRun, current.Length);
                    if (endInRun > current.Length) break;
                    match++;
                }
                builder.Append(current, copied, current.Length - copied);
                updated[index] = builder.ToString();
            }
            runStart = runEnd;
        }

        return matches.Count;
    }
}
