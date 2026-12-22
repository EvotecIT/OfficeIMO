using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Splits a run whose characters no available font covers as written, but which can be written another way without
/// changing what the text says: mathematical letters as styled letters, and a character whose variation selector the
/// fonts do not know as the character alone.
/// </summary>
internal static class PdfCharacterFallback {
    [ThreadStatic] private static bool t_probing;

    /// <summary>Returns the runs that replace <paramref name="run"/>, or null when it can stay as it is.</summary>
    internal static IReadOnlyList<PdfTextRun>? TrySplit(PdfTextRun run, PdfCreateOptions options, PdfStandardFont font) {
        if (t_probing || run.InlineElement != null || run.PlannedFontFallback != null || run.PreservesPaintedGlyphs) return null;
        IReadOnlyList<PdfTextRun>? parts = PdfMathAlphanumericFallback.TrySplit(run, options, font);
        if (parts == null) return TrySplitVariationSequences(run, options, font);
        if (!HasVariationSelector(run.Text)) return parts;
        return parts.SelectMany(part => TrySplitVariationSequences(part, options, font) ?? new List<PdfTextRun> { part }).ToArray();
    }

    /// <summary>Returns how much of the source run's text, from <paramref name="offset"/>, a part of it stands for.</summary>
    internal static int GetSourceLength(string source, int offset, PdfTextRun part) {
        if (part.SourceText != null) return part.SourceText.Length;
        // A mathematical letter is a surrogate pair, written as one base character.
        return string.CompareOrdinal(source, offset, part.Text, 0, part.Text.Length) == 0 ? part.Text.Length : part.Text.Length * 2;
    }

    internal static bool IsCovered(PdfTextRun run, string text, PdfCreateOptions options, PdfStandardFont font) {
        bool previous = t_probing;
        t_probing = true;
        try {
            return PdfTextDiagnostics.AnalyzeGeneratedTextRuns(new[] { run.WithText(text) }, options, font).Count == 0;
        } finally {
            t_probing = previous;
        }
    }

    /// <summary>
    /// Adds the characters behind variation selectors to the text that decides which installed fonts are used, because
    /// few fonts list the selectors. A selector asking for text presentation needs no font of its own; any other keeps
    /// its sequence too, so a font made for it, such as a color emoji font, is still found.
    /// </summary>
    internal static string AddCharactersBehindSelectors(string text) {
        if (!HasVariationSelector(text)) return text;
        var result = new StringBuilder(text.Length);
        var characters = new HashSet<string>(StringComparer.Ordinal);
        foreach (string element in OfficeTextElements.Enumerate(text)) {
            string character = WithoutVariationSelectors(element, out bool textPresentation);
            result.Append(textPresentation ? character : element);
            if (character.Length != element.Length && !textPresentation) characters.Add(character);
        }
        foreach (string character in characters) result.Append('\n').Append(character);
        return result.ToString();
    }

    private static List<PdfTextRun>? TrySplitVariationSequences(PdfTextRun run, PdfCreateOptions options, PdfStandardFont font) {
        string text = run.Text;
        if (run.SourceText != null || !HasVariationSelector(text)) return null;
        List<PdfTextRun>? result = null;
        var replacements = new Dictionary<string, string?>(StringComparer.Ordinal);
        int pending = 0;
        int position = 0;
        foreach (string element in OfficeTextElements.Enumerate(text)) {
            int start = position;
            position += element.Length;
            string character = WithoutVariationSelectors(element, out _);
            if (character.Length == element.Length || character.Length == 0) continue;
            if (!replacements.TryGetValue(element, out string? replacement)) {
                replacement = !IsCovered(run, element, options, font) && IsCovered(run, character, options, font) ? character : null;
                replacements.Add(element, replacement);
            }
            if (replacement == null) continue;
            result ??= new List<PdfTextRun>();
            if (start > pending) result.Add(run.WithText(text.Substring(pending, start - pending)));
            result.Add(run.WithReplacedText(replacement, element));
            pending = position;
        }
        if (result == null) return null;
        if (pending < text.Length) result.Add(run.WithText(text.Substring(pending)));
        PdfTextFallbackPlan.KeepHorizontalOffsetOnFirstGeneratedRun(result);
        return result;
    }

    // Nearly every run has no selector, so this only looks at UTF-16 units: U+FE00–U+FE0F, or the high surrogate
    // of U+E0100–U+E01EF.
    private static bool HasVariationSelector(string? text) {
        if (text == null) return false;
        foreach (char character in text) {
            if (character >= '\uFE00' && character <= '\uFE0F' || character == '\uDB40') return true;
        }
        return false;
    }

    private static string WithoutVariationSelectors(string element, out bool textPresentation) {
        textPresentation = false;
        if (!HasVariationSelector(element)) return element;
        bool other = false;
        var result = new StringBuilder(element.Length);
        for (int index = 0; index < element.Length; index++) {
            int length = char.IsSurrogatePair(element, index) ? 2 : 1;
            int scalar = length == 2 ? char.ConvertToUtf32(element, index) : element[index];
            if (!OfficeTextElements.IsVariationSelector(scalar)) result.Append(element, index, length);
            else if (scalar == 0xFE0E) textPresentation = true;
            else other = true;
            index += length - 1;
        }
        textPresentation &= !other;
        return result.ToString();
    }
}
