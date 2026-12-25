using OfficeIMO.Word.OpenXml;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        /// <summary>
        /// Where the document's text may end a line at a dash. Word breaks after every hyphen and dash, apart from the
        /// cases its East Asian typography settings and languages keep together.
        /// </summary>
        private sealed class NativeLineBreaks {
            // Word lays out text in the Word 2007 and earlier modes without breaks after U+2010 and U+2012.
            private const string OlderDashes = "-\u2013\u2014";
            // The characters Word keeps off the start of a line for each language, as far as they can follow a dash in Latin text.
            private const string SimplifiedChinese = "!%),.:;>?]}\u00A8\u00B0\u00B7\u02C7\u02C9\u2015\u2016\u2019\u201D\u2026\u2236\u3001\u3002";
            private const string TraditionalChinese = "!),.:;?]}\u00A2\u00B7\u2013\u2014\u2019\u201D\u2022\u2026\u2027\u2032\u3001\u3002";
            private const string JapaneseAndKorean = "!%),.:;?]}\u00A2\u00B0\u2019\u201D\u2030\u2032\u2033\u2103\u3001\u3002";
            // The families Word takes for East Asian ones when the font table does not describe them.
            private static readonly HashSet<string> EastAsianFamilies = new(StringComparer.OrdinalIgnoreCase) {
                "SimSun", "\u5B8B\u4F53", "SimHei", "\u9ED1\u4F53", "DengXian", "\u7B49\u7EBF",
                "PMingLiU", "\u65B0\u7D30\u660E\u9AD4", "DFKai-SB", "\u6A19\u6977\u9AD4",
                "MS Mincho", "\uFF2D\uFF33 \u660E\u671D", "MS Gothic", "\uFF2D\uFF33 \u30B4\u30B7\u30C3\u30AF", "Yu Gothic", "\u6E38\u30B4\u30B7\u30C3\u30AF",
                "Batang", "\uBC14\uD0D5", "Gulim", "\uAD74\uB9BC", "Dotum", "\uB3CB\uC6C0"
            };

            private readonly PdfCore.PdfTextLineBreakRules? _plain;
            private readonly PdfCore.PdfTextLineBreakRules? _compressedPunctuation;
            private readonly PdfCore.PdfTextLineBreakRules? _simplifiedChinese, _traditionalChinese, _japaneseAndKorean;

            private NativeLineBreaks(WordDocument document) {
                bool modern = UsesModernNativeWordLayout(document);
                bool older = !modern && (document.SourceFormat == WordFileFormat.Doc || UsesNativeWord2007Layout(document));
                if (older) _plain = new PdfCore.PdfTextLineBreakRules(OlderDashes, string.Empty);
                if (modern) {
                    string dashes = PdfCore.PdfTextLineBreakRules.Default.Dashes;
                    _simplifiedChinese = new PdfCore.PdfTextLineBreakRules(dashes, SimplifiedChinese);
                    _traditionalChinese = new PdfCore.PdfTextLineBreakRules(dashes, TraditionalChinese);
                    _japaneseAndKorean = new PdfCore.PdfTextLineBreakRules(dashes, JapaneseAndKorean);
                } else if (document.SettingsNode().WChild("characterSpacingControl").WVal() is "compressPunctuation" or "compressPunctuationAndJapaneseKana") {
                    _compressedPunctuation = new PdfCore.PdfTextLineBreakRules(older ? string.Empty : "\u2010\u2012\u2013", string.Empty);
                }
            }

            internal static NativeLineBreaks? Create(WordDocument? document) => document == null ? null : new NativeLineBreaks(document);

            /// <summary>
            /// The rules for a run's text, or null for the ones every Word document follows. They matter to a run with a dash and to
            /// one that starts with a character its language keeps off the start of a line, as a dash can end the run before it.
            /// </summary>
            internal PdfCore.PdfTextLineBreakRules? For(string text, string? eastAsianLanguage, string? eastAsianFont, NativeFontMap? fonts, Func<bool> keepsLineStarts) {
                bool hasDash = text.Any(character => PdfCore.PdfTextLineBreakRules.Default.Dashes.IndexOf(character) >= 0);
                if (!hasDash && (_simplifiedChinese == null || text.Length == 0)) return null;
                if (_compressedPunctuation != null) return IsEastAsianFont(eastAsianFont, fonts) ? _compressedPunctuation : _plain;
                PdfCore.PdfTextLineBreakRules? rules = _simplifiedChinese == null ? _plain : GetNativeThemeEastAsianScript(eastAsianLanguage) switch {
                    "Hans" => _simplifiedChinese,
                    "Hant" => _traditionalChinese,
                    "Jpan" or "Hang" => _japaneseAndKorean,
                    _ => null
                };
                if (!hasDash && rules?.NotAtLineStart.IndexOf(text[0]) is not >= 0) return null;
                return rules == _plain || keepsLineStarts() ? rules : null;
            }

            private static bool IsEastAsianFont(string? family, NativeFontMap? fonts) => !string.IsNullOrWhiteSpace(family) &&
                (fonts?.HasEastAsianCharset(family!) ?? EastAsianFamilies.Contains(family!.Trim()));
        }
    }
}
