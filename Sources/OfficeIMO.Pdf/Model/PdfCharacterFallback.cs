using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Splits a run whose characters no available font covers as written, but which can be written another way without
/// changing what the text says: mathematical letters as styled letters, and a character whose variation selector the
/// fonts do not know as the character alone. Text in Symbol, Wingdings or Webdings, which documents store as character
/// codes, is written as the characters the codes stand for when the font itself is not available.
/// </summary>
internal static class PdfCharacterFallback {
    [ThreadStatic] private static bool t_probing;

    /// <summary>Returns the runs that replace <paramref name="run"/>, or null when it can stay as it is.</summary>
    internal static IReadOnlyList<PdfTextRun>? TrySplit(PdfTextRun run, PdfCreateOptions options, PdfStandardFont font) {
        if (t_probing || run.InlineElement != null || run.PreservesPaintedGlyphs) return null;
        // Coverage probes resolve the planned family. Keep that plan on each part and preserve the original sequence for extraction.
        if (run.PlannedFontFallback != null) return TrySplitVariationSequences(run, options, font);
        if (TrySplitSymbolCodes(run, options, font) is { } symbols) return symbols;
        IReadOnlyList<PdfTextRun>? parts = PdfMathAlphanumericFallback.TrySplit(run, options, font);
        if (parts == null) return TrySplitVariationSequences(run, options, font);
        return HasVariationSelector(run.Text) ? SplitVariationSequences(parts, options, font) : parts;
    }

    // Kept apart so a run that stays as it is, which is nearly every run, allocates no closure.
    private static PdfTextRun[] SplitVariationSequences(IReadOnlyList<PdfTextRun> parts, PdfCreateOptions options, PdfStandardFont font) =>
        parts.SelectMany(part => TrySplitVariationSequences(part, options, font) ?? new List<PdfTextRun> { part }).ToArray();

    /// <summary>Returns how much of the source run's text, from <paramref name="offset"/>, a part of it stands for.</summary>
    internal static int GetSourceLength(string source, int offset, PdfTextRun part) {
        if (part.SourceText != null) return part.SourceText.Length;
        // Symbol codes keep their number of characters, or gain one for a surrogate pair.
        if (part.Text.Length >= source.Length - offset) return source.Length - offset;
        // A mathematical letter is a surrogate pair, written as one base character.
        return string.CompareOrdinal(source, offset, part.Text, 0, part.Text.Length) == 0 ? part.Text.Length : part.Text.Length * 2;
    }

    /// <summary>Returns where in the source run the character at <paramref name="index"/> of a part starts.</summary>
    internal static int GetSourceIndex(string source, int offset, PdfTextRun part, int index) {
        int length = GetSourceLength(source, offset, part);
        if (part.SourceText != null || length == part.Text.Length) return offset + index;
        // A mathematical letter is shorter in the part than in the source.
        if (length > part.Text.Length) return offset + index * 2;
        // One symbol code can stand for a surrogate pair.
        int position = offset;
        for (int current = 0; current < index; current += char.IsSurrogatePair(part.Text, current) ? 2 : 1)
            position += char.IsSurrogatePair(source, position) ? 2 : 1;
        return position;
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

    private static List<PdfTextRun>? TrySplitSymbolCodes(PdfTextRun run, PdfCreateOptions options, PdfStandardFont font) {
        if (!TryMapSymbolCodes(run.FontFamily, run.Text, out string? mapped) || run.SourceText != null || UsesSymbolCodes(run, options, font)) return null;
        PdfTextRun plain = run.WithoutFontFamily();
        // All or nothing: a run that is half letters and half symbols would say something else.
        if (IsCovered(plain, mapped!, options, font)) return new List<PdfTextRun> { plain.WithText(mapped!) };
        // An installed Symbol font keyed by Unicode has the characters text fonts lack.
        if (!TryMapSymbolCodes(run.FontFamily, mapped!, out _) && IsCovered(run, mapped!, options, font)) return new List<PdfTextRun> { run.WithText(mapped!) };
        // Letters say something without the font, but private-use codes mean nothing, so those become characters even when some have no glyph.
        return run.Text.Any(character => character is >= '\uF020' and <= '\uF0FF') ? new List<PdfTextRun> { plain.WithText(mapped!) } : null;
    }

    /// <summary>Gives the characters that text in Symbol, Wingdings or Webdings stands for, when it holds any of their codes.</summary>
    internal static bool TryMapSymbolCodes(string? fontFamily, string? text, out string? mapped) {
        mapped = null;
        if (string.IsNullOrEmpty(text) || fontFamily == null ||
            PdfSymbolicFontEncoding.ForFamily(fontFamily) is not string encoding) return false;
        StringBuilder? result = null;
        for (int index = 0; index < text!.Length; index++) {
            int code = text[index] is >= '\uF020' and <= '\uF0FF' ? text[index] - 0xF000 : text[index];
            // Documents put ordinary non-breaking spaces between symbols.
            string symbol = code >= 0x20 && code <= 0xFF && text[index] != '\u00A0' ? PdfSymbolicFontEncoding.GetCharacter(encoding, code) : string.Empty;
            if (symbol.Length > 0) (result ??= new StringBuilder(text, 0, index, text.Length + 8)).Append(symbol);
            else result?.Append(text[index]);
        }
        mapped = result?.ToString();
        return mapped != null && !string.Equals(mapped, text, StringComparison.Ordinal);
    }

    private static bool UsesSymbolCodes(PdfTextRun run, PdfCreateOptions options, PdfStandardFont font) {
        if (options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace face))
            return options.TryGetNamedFontProgram(face, out PdfTrueTypeFontProgram? named) && named?.UsesSymbolCodes == true;
        return options.TryGetEmbeddedStandardFontProgram(run.StandardFont ?? font, out PdfTrueTypeFontProgram? embedded) && embedded?.UsesSymbolCodes == true;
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
