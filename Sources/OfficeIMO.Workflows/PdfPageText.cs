using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

/// <summary>Writes page numbers and watermarks on existing pages, with an installed font where the standard ones have no letters for the text.</summary>
internal static class PdfPageText {
    /// <summary>Families that join Indic letters, which the broad Unicode fonts leave apart.</summary>
    private const string JoiningFamilies = "Nirmala UI, Kohinoor Devanagari, Noto Sans Devanagari, Noto Sans Bengali, Noto Sans Gujarati, Noto Sans Gurmukhi, "
        + "Noto Sans Kannada, Noto Sans Malayalam, Noto Sans Oriya, Noto Sans Sinhala, Noto Sans Tamil, Noto Sans Telugu";

    /// <summary>
    /// Families for the other scripts in everyday use that the document font lists miss on some system. Linux installs one
    /// Noto family for each script; Windows and macOS have families of their own.
    /// </summary>
    private const string OtherScripts = "Noto Sans, Segoe UI, Leelawadee UI, Myanmar Text, Ebrima, Microsoft Himalaya, Khmer MN, Myanmar MN, Malayalam MN, Kefa, "
        + "Noto Sans Armenian, Noto Sans Ethiopic, Noto Sans Georgian, Noto Sans Hebrew, Noto Sans Khmer, Noto Sans Lao, Noto Sans Myanmar, Noto Sans Thai, Noto Serif Tibetan";

    /// <summary>Returns the size used in points, which is below the chosen one when the wording is long.</summary>
    internal static double AddPageNumbers(PdfDocument document, PdfPageNumberOptions options, CancellationToken cancellationToken = default) {
        options = options.Clone();
        options.Validate();
        options.RenderingOptions ??= Fonts(options.Text);
        return document.Stamp.WritePageNumbers(options, cancellationToken);
    }

    internal static void AddWatermark(PdfDocument document, PdfWatermarkOptions options, CancellationToken cancellationToken = default) {
        options = options.Clone();
        if (options.ImageBytes is null) options.RenderingOptions ??= Fonts(options.Text);
        document.Stamp.Watermark(options, cancellationToken);
    }

    /// <summary>
    /// The standard fonts write Western European text only. For anything else, takes installed fonts until every character
    /// has one, whichever of the usual families happen to be installed.
    /// </summary>
    internal static PdfCreateOptions? Fonts(string text, Func<string, PdfEmbeddedFontFamily?>? find = null) {
        find ??= static name => PdfEmbeddedFontFamily.TryFromSystem(name, out PdfEmbeddedFontFamily? family) ? family : null;
        var missing = new List<string>();
        for (TextElementEnumerator element = StringInfo.GetTextElementEnumerator(text); element.MoveNext();) {
            string character = element.GetTextElement();
            if (!PdfWinAnsiEncoding.CanEncode(character, out _) && !missing.Contains(character)) missing.Add(character);
        }
        if (missing.Count == 0) return null;
        const string Families = PdfCreateOptions.DefaultDocumentFontFamilyFallback + ", " + JoiningFamilies + ", "
            + PdfCreateOptions.DefaultDocumentMultilingualFontFamilyFallback + ", " + OtherScripts + ", "
            + PdfCreateOptions.DefaultDocumentSymbolAndEmojiFontFamilyFallback;
        var chosen = new List<PdfEmbeddedFontFallbackCandidate>();
        var baseFonts = new Dictionary<string, PdfEmbeddedFontFallbackCandidate>(StringComparer.Ordinal);
        foreach (string name in Families.Split(',').Select(static name => name.Trim()).Distinct(StringComparer.OrdinalIgnoreCase)) {
            if (find(name) is not { } family) continue;
            var candidate = new PdfEmbeddedFontFallbackCandidate(family);
            PdfEmbeddedFontFallbackCandidate[] familyFonts = [candidate];
            if (missing.RemoveAll(character => {
                if (PdfTextDiagnostics.PlanEmbeddedFontFallbackText(character, familyFonts, string.Empty,
                        PdfTextShapingMode.UnicodeScalar, requireVariationSelectors: true).IsFullyCovered) return true;

                // Keep the first base glyph in reserve while looking for a font that covers the whole sequence.
                if (!baseFonts.ContainsKey(character) && OfficeTextElements.ContainsVariationSelector(character)
                    && PdfTextDiagnostics.PlanEmbeddedFontFallbackText(character, familyFonts).IsFullyCovered) {
                    baseFonts.Add(character, candidate);
                }
                return false;
            }) == 0) continue;
            chosen.Add(candidate);
            if (missing.Count == 0) break;
        }
        foreach (string character in missing) {
            if (baseFonts.TryGetValue(character, out var candidate) && !chosen.Contains(candidate)) chosen.Add(candidate);
        }
        // Without the font's own shaping, Indic letters would stand apart instead of joining.
        var options = new PdfCreateOptions { TextShapingMode = PdfTextShapingMode.OpenTypeLigatures };
        options.RegisterAutomaticFontFallbackCandidates(chosen, []);
        return options;
    }
}
