using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private enum NativeFontSlot { Default, HighAnsi, EastAsia, RightToLeft }

        /// <summary>
        /// The fonts a run draws its non-ASCII characters with. Word chooses the font of each character by its script:
        /// ideographs, kana and Hangul take the East Asian font, other characters beyond ASCII the high-ANSI font.
        /// </summary>
        /// <param name="HighAnsi">The registered high-ANSI family, or null when the run's font also draws those characters.</param>
        /// <param name="HighAnsiSlot">The standard slot of the high-ANSI font when it is not a named family.</param>
        /// <param name="EastAsia">The registered families for East Asian characters, in the order Word tries them.</param>
        /// <param name="EastAsiaHint">Whether the characters several scripts share take the East Asian font.</param>
        private sealed record NativeScriptFonts(string? HighAnsi, PdfCore.PdfStandardFont? HighAnsiSlot,
            IReadOnlyList<NativeEastAsianFont> EastAsia, bool EastAsiaHint) {
            /// <summary>The face the run is drawn with when it lacks Arabic or Hebrew letters, and the font that draws them instead.</summary>
            public NativeRightToLeftSubstitute? RightToLeft { get; init; }
            /// <summary>Whether lines of the family lack the room that Word leaves in an East Asian font.</summary>
            public Func<string?, bool> OmitsEastAsianLeading { get; init; } = _ => false;
            /// <summary>The font of the characters beyond the ANSI set when the high-ANSI font does not draw them.</summary>
            public (string? Family, PdfCore.PdfStandardFont? Slot) BeyondAnsi { get; init; }
            /// <summary>The font of the numbers of a right-to-left run when it isn't the run's own font.</summary>
            public (string? Family, PdfCore.PdfStandardFont? Slot) Numbers { get; init; }
        }

        private sealed record NativeRightToLeftSubstitute(OfficeOpenTypeReader Own, string? Family, PdfCore.PdfStandardFont? Slot);

        /// <summary>
        /// The font Word draws Arabic and Hebrew letters with when the run's own font has none: Courier New for a
        /// fixed-width face, Arial for a sans serif one and Times New Roman for every other, by its PANOSE classification.
        /// </summary>
        private static string GetNativeRightToLeftSubstitute(OfficeOpenTypeReader font) {
            byte[]? panose = font.ReadPanose();
            if (panose == null || panose[0] != 2) return "Times New Roman";
            return panose[3] == 9 ? "Courier New" : panose[1] >= 11 && panose[1] <= 15 ? "Arial" : "Times New Roman";
        }

        private static bool IsNativeRightToLeftLetter(int codePoint) =>
            codePoint >= 0x0590 && codePoint <= 0x06FF || codePoint >= 0x0750 && codePoint <= 0x077F ||
            codePoint >= 0x08A0 && codePoint <= 0x08FF || codePoint >= 0xFB1D && codePoint <= 0xFDFF ||
            codePoint >= 0xFE70 && codePoint <= 0xFEFE;

        /// <summary>A registered family that draws East Asian characters, with the characters it covers.</summary>
        private sealed class NativeEastAsianFont {
            private readonly OfficeOpenTypeReader _reader;
            private readonly Dictionary<int, bool> _covered = new();
            private readonly bool? _declaresEastAsian;

            internal NativeEastAsianFont(string family, OfficeOpenTypeReader reader) {
                Family = family;
                _reader = reader;
                _declaresEastAsian = reader.ReadEastAsianCodePages();
            }

            internal string Family { get; }

            // Word draws no character that only the hint sends here with a font that declares no East Asian code page. A subset
            // keeps that declaration whatever characters it has; a font without one is judged by its kana, ideographs and Hangul.
            internal bool Covers(int codePoint) {
                if (!_covered.TryGetValue(codePoint, out bool covered))
                    _covered[codePoint] = covered = _reader.MapGlyph(codePoint) != 0 &&
                        (ClassifyNativeCharacter(codePoint, false) == NativeFontSlot.EastAsia ||
                         (_declaresEastAsian ?? (Covers(0x304B) || Covers(0x4E00) || Covers(0xAC00))));
                return covered;
            }
        }

        // The faces Word turns to for an East Asian character the run's own font lacks.
        private static readonly string[] NativeEastAsianFontLinks = {
            "MS Mincho", "Yu Gothic", "Microsoft JhengHei", "Microsoft YaHei", "Malgun Gothic"
        };

        // The Windows fonts for the character set a font-table entry declares, when the font itself is missing.
        // Word draws a missing Japanese font with Yu Gothic. Its family counts only when the entry names a Latin alternate.
        // Word for Mac draws a missing roman one with Hiragino Mincho, which MS Mincho stands in for elsewhere.
        private static IReadOnlyList<string> GetNativeEastAsianSubstitutes(string name, string? charset, string? family, bool latinAlternate, bool windowsEdition) => charset?.Trim().ToUpperInvariant() switch {
            "80" => name.Trim() == "Arial Unicode MS" ? new[] { "Arial", "MS Gothic", "Yu Gothic" } :
                !windowsEdition && family == "roman" ? new[] { "Hiragino Mincho ProN", "MS Mincho", "Yu Mincho", "Yu Gothic" } :
                latinAlternate && family == "roman" ? new[] { "HGPMinchoE", "MS Mincho", "Yu Gothic" } :
                latinAlternate && family == "modern" ? new[] { "MS Mincho", "Yu Gothic" } :
                latinAlternate && family is null or "auto" ? new[] { "Klee One", "MS Mincho", "Yu Gothic" } :
                family == "roman" ? new[] { "Yu Gothic", "MS Mincho" } : new[] { "Yu Gothic", "MS Gothic" },
            "81" => family == "roman" ? new[] { "Batang", "Malgun Gothic" } : new[] { "Malgun Gothic" },
            "86" => family == "roman" ? new[] { "SimSun", "Microsoft YaHei" } : new[] { "Microsoft YaHei", "SimSun" },
            "88" => family == "roman" ? new[] { "PMingLiU", "Microsoft JhengHei" } : new[] { "Microsoft JhengHei", "PMingLiU" },
            _ => Array.Empty<string>()
        };

        private static NativeRunFontFamilies ResolveNativeEffectiveFontFamilies(WordParagraph run,
            NativeCharacterStyleDefaults character, NativeParagraphStyleDefaults paragraph,
            NativeTableRunStyleDefaults table, NativeDocumentDefaults document) =>
            GetNativeRunFontFamilies(run._document, GetNativeRunProperties(run).WChild("rFonts"))
                .Inherit(character.FontFamilies).Inherit(paragraph.FontFamilies).Inherit(table.FontFamilies).Inherit(document.FontFamilies);

        /// <summary>Registers the fonts the run's non-ASCII characters need besides the run's own font.</summary>
        private static void RegisterNativeScriptFonts(WordParagraph run, NativeRunFontFamilies families,
            PdfCore.PdfCreateOptions options, HashSet<string> registeredFamilies, HashSet<PdfCore.PdfStandardFont> registeredSlots,
            bool allowSystemFontEmbedding, NativeFontMap map) {
            string text = run.Text;
            if (TakesNativeNumberFont(run)) RegisterNativeFontCandidate(families.Ascii, options, registeredFamilies, registeredSlots, allowSystemFontEmbedding, map);
            if (!HasNativeNonAsciiText(text)) return;
            bool hint = HasNativeEastAsiaHint(run, families.EastAsia);
            bool highAnsi = false;
            var eastAsian = new HashSet<int>();
            for (int index = 0; index < text.Length; index += NativeCharacterLength(text, index)) {
                int codePoint = NativeCodePoint(text, index);
                NativeFontSlot slot = ClassifyNativeCharacter(codePoint, hint);
                highAnsi |= slot == NativeFontSlot.HighAnsi;
                if (slot == NativeFontSlot.RightToLeft) map.RightToLeftText.Add(codePoint);
                if (slot == NativeFontSlot.EastAsia) eastAsian.Add(codePoint);
            }
            if (highAnsi)
                foreach (string? font in new[] { GetNativeHighAnsiFont(families), GetNativeBeyondAnsiFont(families, map) })
                    if (font != null) RegisterNativeFontCandidate(font, options, registeredFamilies, registeredSlots, allowSystemFontEmbedding, map);
            if (eastAsian.Count > 0)
                map.RegisterEastAsianFonts(options, families.EastAsia, eastAsian, allowSystemFontEmbedding && map.UsesInstalledFonts);
        }

        private static NativeScriptFonts? ResolveNativeScriptFonts(WordParagraph run, NativeRunFontFamilies families, string? ownFamily, PdfCore.PdfStandardFont? ownSlot,
            bool bold, bool italic, NativeFontMap? map) {
            bool numbers = TakesNativeNumberFont(run);
            if (map == null || !numbers && !HasNativeNonAsciiText(run.Text)) return null;
            // A right-to-left or complex-script run draws all its other characters with its complex-script font.
            bool complexScript = IsNativeComplexScriptRun(run, GetNativeRunProperties(run));
            (string? highAnsi, PdfCore.PdfStandardFont? highAnsiSlot) = Find(GetNativeHighAnsiFont(families));
            (string? Family, PdfCore.PdfStandardFont? Slot) beyondAnsi = Find(GetNativeBeyondAnsiFont(families, map));
            IReadOnlyList<NativeEastAsianFont> eastAsia = map.GetEastAsianFonts(families.EastAsia);
            (string? Family, PdfCore.PdfStandardFont? Slot) numberFont = numbers ? FindAny(families.Ascii) : default;
            if (numberFont == (ownFamily, ownSlot)) numberFont = default;
            NativeRightToLeftSubstitute? rightToLeft = map.GetRightToLeftSubstitute(ownFamily, ownSlot, bold, italic);
            return highAnsi == null && highAnsiSlot == null && beyondAnsi == default && numberFont == default && eastAsia.Count == 0 && rightToLeft == null ? null
                : new NativeScriptFonts(highAnsi, highAnsiSlot, eastAsia, HasNativeEastAsiaHint(run, families.EastAsia)) {
                    RightToLeft = rightToLeft, BeyondAnsi = beyondAnsi, Numbers = numberFont,
                    OmitsEastAsianLeading = family => map.OmitsEastAsianLeading(family, complexScript)
                };

            (string? Family, PdfCore.PdfStandardFont? Slot) Find(string? font) => complexScript ? default : FindAny(font);

            (string? Family, PdfCore.PdfStandardFont? Slot) FindAny(string? font) =>
                font == null ? default : map.TryGetNamedFontFamily(font, out string? family) ? (family, null)
                : map.TryGetFontSlot(font, out PdfCore.PdfStandardFont slot) ? (null, slot) : default;
        }

        /// <summary>Whether a run has digits that Word draws with the ascii font although the run is right-to-left, as in every language but Hebrew.</summary>
        private static bool TakesNativeNumberFont(WordParagraph run) {
            if (run.Text?.Any(character => character is >= '0' and <= '9') != true) return false;
            OfficeXmlNode properties = GetNativeRunProperties(run);
            if (!ResolveNativeRunOnOff(run, properties, "rtl")) return false;
            string? language = properties.WChild("lang").WAttr("bidi") ??
                WordStyleCatalog.For(run._document).DocumentDefaultsNode().WChild("rPrDefault").WChild("rPr").WChild("lang").WAttr("bidi");
            return GetNativeThemeComplexScript(language) != "Hebr";
        }

        // One comma, full stop or colon between two digits belongs to the number.
        private static bool IsNativeNumberCharacter(string text, int index) => text[index] is >= '0' and <= '9' ||
            text[index] is ',' or '.' or ':' && index > 0 && index + 1 < text.Length &&
            text[index - 1] is >= '0' and <= '9' && text[index + 1] is >= '0' and <= '9';

        /// <summary>The font of the run's characters beyond ASCII when it isn't the run's own font.</summary>
        private static string? GetNativeHighAnsiFont(NativeRunFontFamilies families) => families.Ascii != null && families.HighAnsi != null &&
            !string.Equals(NormalizeNativeFontFamily(families.Ascii), NormalizeNativeFontFamily(families.HighAnsi), StringComparison.OrdinalIgnoreCase)
            ? families.HighAnsi : null;

        /// <summary>The font of the run's characters beyond the ANSI set when the high-ANSI font does not draw them.</summary>
        private static string? GetNativeBeyondAnsiFont(NativeRunFontFamilies families, NativeFontMap map) =>
            map.DrawsOnlyAnsi(families.HighAnsi ?? families.Ascii) ? NativeBeyondAnsiFont : null;

        // Word follows the hint whatever the run's language is, unless the run has no East Asian font or it is Times New Roman.
        private static bool HasNativeEastAsiaHint(WordParagraph run, string? eastAsianFont) =>
            eastAsianFont != null && !string.Equals(eastAsianFont.Trim(), "Times New Roman", StringComparison.OrdinalIgnoreCase) &&
            GetNativeRunProperties(run).WChild("rFonts").WAttr("hint") == "eastAsia";

        private static bool HasNativeNonAsciiText(string? text) {
            if (text == null) return false;
            foreach (char value in text) if (value > 0x7F) return true;
            return false;
        }

        /// <summary>Splits text where its characters take another of the run's fonts.</summary>
        private static IEnumerable<NativeCasedTextSegment> SplitNativeScriptSegments(NativeCasedTextSegment source) {
            NativeScriptFonts? fonts = source.Style.ScriptFonts;
            string text = source.Text;
            if (fonts == null || fonts.Numbers == default && !HasNativeNonAsciiText(text)) {
                yield return source;
                yield break;
            }
            int start = 0;
            NativeResolvedTextStyle? current = null;
            string? currentKey = null;
            bool latin = false;
            for (int index = 0; index < text.Length;) {
                int length = NativeCharacterLength(text, index);
                // A combining mark or variation selector stays with its base character.
                NativeResolvedTextStyle style = source.Style;
                string key = string.Empty;
                if (current.HasValue && IsNativeCombiningCharacter(text, index)) {
                    index += length;
                    continue;
                }
                int codePoint = NativeCodePoint(text, index);
                // A number after Latin letters belongs to them, and keeps their font.
                if (char.IsLetter(text, index)) latin = !IsNativeRightToLeftLetter(codePoint);
                if (fonts.Numbers != default && !latin && IsNativeNumberCharacter(text, index)) {
                    style = style with { FontFamily = fonts.Numbers.Family, Font = fonts.Numbers.Slot };
                    key = "n";
                }
                switch (ClassifyNativeCharacter(codePoint, fonts.EastAsiaHint)) {
                    case NativeFontSlot.HighAnsi when fonts.BeyondAnsi != default && !IsNativeAnsiCharacter(codePoint):
                        style = style with { FontFamily = fonts.BeyondAnsi.Family, Font = fonts.BeyondAnsi.Slot };
                        key = "b";
                        break;
                    case NativeFontSlot.HighAnsi when fonts.HighAnsi != null:
                        style = style with { FontFamily = fonts.HighAnsi, Font = null };
                        key = "h";
                        break;
                    case NativeFontSlot.HighAnsi when fonts.HighAnsiSlot != null:
                        style = style with { FontFamily = null, Font = fonts.HighAnsiSlot };
                        key = "h";
                        break;
                    case NativeFontSlot.RightToLeft when fonts.RightToLeft is { } substitute && substitute.Own.MapGlyph(codePoint) == 0:
                        style = style with { FontFamily = substitute.Family, Font = substitute.Slot };
                        key = "r";
                        break;
                    case NativeFontSlot.EastAsia:
                        foreach (NativeEastAsianFont font in fonts.EastAsia) {
                            if (!font.Covers(codePoint)) continue;
                            style = style with { FontFamily = font.Family, Font = null };
                            key = font.Family;
                            break;
                        }
                        break;
                }
                if (key != currentKey) {
                    if (current.HasValue) yield return new NativeCasedTextSegment(text.Substring(start, index - start), current.Value);
                    start = index;
                    current = key.Length == 0 ? style : style with { TextSpacing = style.TextSpacing with { OmitsEastAsianLeading = fonts.OmitsEastAsianLeading(style.FontFamily) } };
                    currentKey = key;
                }
                index += length;
            }
            if (current.HasValue) yield return new NativeCasedTextSegment(text.Substring(start), current.Value);
        }

        private static bool IsNativeCombiningCharacter(string text, int index) =>
            System.Globalization.CharUnicodeInfo.GetUnicodeCategory(text, index) is
                System.Globalization.UnicodeCategory.NonSpacingMark or System.Globalization.UnicodeCategory.EnclosingMark;

        private static int NativeCharacterLength(string text, int index) =>
            char.IsHighSurrogate(text[index]) && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1]) ? 2 : 1;

        private static int NativeCodePoint(string text, int index) =>
            NativeCharacterLength(text, index) == 2 ? char.ConvertToUtf32(text[index], text[index + 1]) : text[index];

        /// <summary>The font slot of a character, following the Unicode ranges Word documents for w:rFonts.</summary>
        private static NativeFontSlot ClassifyNativeCharacter(int codePoint, bool eastAsiaHint) {
            if (codePoint < 0x80) return NativeFontSlot.Default;
            if (codePoint >= 0x1100 && codePoint <= 0x11FF || codePoint >= 0x2E80 && codePoint <= 0xA4CF ||
                codePoint >= 0xAC00 && codePoint <= 0xD7AF || codePoint >= 0xF900 && codePoint <= 0xFAFF ||
                codePoint >= 0xFE30 && codePoint <= 0xFE6F || codePoint >= 0xFF00 && codePoint <= 0xFFEF ||
                codePoint >= 0x20000 && codePoint <= 0x3FFFF) return NativeFontSlot.EastAsia;
            if (IsNativeRightToLeftLetter(codePoint)) return NativeFontSlot.RightToLeft;
            // Indic and other complex scripts, private-use symbols and emoji keep the run's own font.
            if (codePoint >= 0x0590 && codePoint <= 0x10FF || codePoint >= 0x1200 && codePoint <= 0x1DFF ||
                codePoint >= 0xD800 && codePoint <= 0xF8FF || codePoint >= 0xFB1D && codePoint <= 0xFE2F ||
                codePoint >= 0xFE70) return NativeFontSlot.Default;
            return eastAsiaHint && IsNativeSharedEastAsianCharacter(codePoint) ? NativeFontSlot.EastAsia : NativeFontSlot.HighAnsi;
        }

        // Characters that take the East Asian font only when the run's hint asks for it.
        private static bool IsNativeSharedEastAsianCharacter(int codePoint) => codePoint switch {
            0xA1 or 0xA4 or 0xA7 or 0xA8 or 0xAA or 0xAD or 0xAF or 0xD7 or 0xF7 => true,
            >= 0xB0 and <= 0xB4 or >= 0xB6 and <= 0xBA or >= 0xBC and <= 0xBF => true,
            >= 0x02B0 and <= 0x04FF or >= 0x2000 and <= 0x2BFF => true,
            _ => false
        };
    }
}
