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
            // The families Word takes for East Asian ones when the font table does not describe them, next to those with an East Asian name.
            private static readonly HashSet<string> EastAsianFamilies = new(StringComparer.OrdinalIgnoreCase) {
                "SimSun", "NSimSun", "SimHei", "DengXian", "FangSong", "KaiTi", "Microsoft YaHei",
                "MingLiU", "PMingLiU", "DFKai-SB", "Microsoft JhengHei",
                "MS Mincho", "MS PMincho", "MS Gothic", "MS PGothic", "Meiryo", "Yu Mincho", "Yu Gothic",
                "Batang", "Gulim", "Dotum", "Malgun Gothic"
            };

            private readonly PdfCore.PdfTextLineBreakRules? _plain;
            private readonly PdfCore.PdfTextLineBreakRules? _compressedPunctuation;
            private readonly PdfCore.PdfTextLineBreakRules? _simplifiedChinese, _traditionalChinese, _japaneseAndKorean;

            private readonly PdfCore.PdfPunctuationFit _punctuation, _spaces;
            private readonly Dictionary<(PdfCore.PdfTextLineBreakRules Rules, PdfCore.PdfPunctuationFit Punctuation, bool BreaksAroundMarks, PdfCore.PdfMarkPairs Pairs), PdfCore.PdfTextLineBreakRules> _withPunctuation = new();

            private NativeLineBreaks(WordDocument document) {
                bool modern = UsesModernNativeWordLayout(document);
                bool compresses = CompressesNativePunctuation(document);
                if (UsesNativeEastAsianLayout(document))
                    // The Word 2013 layout fits marks only into justified lines, and always squeezes the space around Latin text there.
                    _punctuation = PdfCore.PdfPunctuationFit.Hangs | (compresses ? PdfCore.PdfPunctuationFit.Compresses : 0) |
                        (modern || compresses ? PdfCore.PdfPunctuationFit.Gaps : 0) | (modern ? 0 : PdfCore.PdfPunctuationFit.AnyAlignment);
                bool squeezesSpaces = SqueezesNativeOlderSpaces(document);
                if (squeezesSpaces) _spaces = PdfCore.PdfPunctuationFit.Spaces;
                BalancesSpaces = BalancesNativeCharacterWidths(document) && HasNativeEastAsianDefaultFont(document);
                bool older = !modern && (document.SourceFormat == WordFileFormat.Doc || UsesNativeWord2007Layout(document));
                if (older) _plain = new PdfCore.PdfTextLineBreakRules(OlderDashes, string.Empty);
                if (modern) {
                    string dashes = PdfCore.PdfTextLineBreakRules.Default.Dashes;
                    _simplifiedChinese = new PdfCore.PdfTextLineBreakRules(dashes, SimplifiedChinese);
                    _traditionalChinese = new PdfCore.PdfTextLineBreakRules(dashes, TraditionalChinese);
                    _japaneseAndKorean = new PdfCore.PdfTextLineBreakRules(dashes, JapaneseAndKorean);
                } else if (squeezesSpaces) {
                    _compressedPunctuation = new PdfCore.PdfTextLineBreakRules(older ? string.Empty : "\u2010\u2012\u2013", string.Empty);
                }
            }

            /// <summary>
            /// Whether the document balances single and double byte characters, which only one with an East Asian default font does,
            /// whatever fonts its runs name.
            /// </summary>
            internal bool BalancesSpaces { get; }

            internal static NativeLineBreaks? Create(WordDocument? document) => document == null ? null : new NativeLineBreaks(document);

            /// <summary>
            /// The rules for a run's text, or null for the ones every Word document follows. They matter to a run with a dash and to
            /// one that starts with a character its language keeps off the start of a line, as a dash can end the run before it.
            /// East Asian text has them for its punctuation marks, and all text where the spaces of a line give way.
            /// </summary>
            internal PdfCore.PdfTextLineBreakRules? For(string text, string? eastAsianLanguage, string? eastAsianFont, bool hint, NativeFontMap? fonts,
                Func<NativeParagraphSpacing> paragraphSpacing) {
                PdfCore.PdfTextLineBreakRules? rules = ForDashes(text, eastAsianLanguage, () => paragraphSpacing().Kinsoku != false);
                PdfCore.PdfPunctuationFit punctuation = ContainsEastAsianText(text) ? _punctuation : 0;
                // Only Chinese, Japanese and Korean keep marks off the start and the end of a line, and Korean marks don't hang.
                bool keepsMarks = true;
                PdfCore.PdfMarkPairs pairs = PdfCore.PdfMarkPairs.None;
                if (punctuation != 0) {
                    string? script = GetNativeThemeEastAsianScript(eastAsianLanguage);
                    pairs = script switch {
                        "Hans" => PdfCore.PdfMarkPairs.SimplifiedChinese,
                        "Hant" => PdfCore.PdfMarkPairs.TraditionalChinese,
                        "Jpan" => PdfCore.PdfMarkPairs.Japanese,
                        "Hang" => PdfCore.PdfMarkPairs.None,
                        _ => PdfCore.PdfMarkPairs.Brackets
                    };
                    NativeParagraphSpacing spacing = paragraphSpacing();
                    // Up to Word 2010 a paragraph that turns the rules off keeps them for its marks.
                    keepsMarks = script != null && (spacing.Kinsoku != false || _simplifiedChinese == null);
                    if (!keepsMarks || script == "Hang" || spacing.OverflowPunctuation == false) punctuation &= ~PdfCore.PdfPunctuationFit.Hangs;
                }
                // Balanced spaces next to an East Asian font keep the width of half a narrow character. Text with Times New Roman for its
                // East Asian characters makes its wide spaces as wide as the average character of its own font.
                punctuation |= _spaces;
                if (BalancesSpaces && string.Equals(eastAsianFont, "Times New Roman", StringComparison.OrdinalIgnoreCase)) {
                    punctuation |= PdfCore.PdfPunctuationFit.AverageSpaces;
                } else if (BalancesSpaces && IsEastAsianFont(eastAsianFont, fonts)) {
                    punctuation |= PdfCore.PdfPunctuationFit.BalancedSpaces;
                    if (hint && ContainsHintedCharacter(text)) punctuation |= PdfCore.PdfPunctuationFit.EastAsianSymbols;
                }
                return punctuation == 0 ? rules : WithPunctuation(rules, punctuation, pairs, breaksAroundMarks: !keepsMarks);
            }

            /// <summary>The rules of a space that is as wide as half of an East Asian character.</summary>
            internal PdfCore.PdfTextLineBreakRules WithWideSpaces(PdfCore.PdfTextLineBreakRules? rules) => WithPunctuation(rules,
                (rules?.Punctuation ?? 0) | PdfCore.PdfPunctuationFit.WideSpaces, rules?.MarkPairs ?? PdfCore.PdfMarkPairs.None, rules?.BreaksAroundMarks ?? false);

            private static bool ContainsHintedCharacter(string text) {
                for (int index = 0; index < text.Length; index += NativeCharacterLength(text, index)) {
                    int codePoint = NativeCodePoint(text, index);
                    if (ClassifyNativeCharacter(codePoint, true) != ClassifyNativeCharacter(codePoint, false)) return true;
                }
                return false;
            }

            /// <summary>The rules of a mark that closes up with the one after it.</summary>
            internal PdfCore.PdfTextLineBreakRules WithNarrowedMark(PdfCore.PdfTextLineBreakRules rules) =>
                WithPunctuation(rules, rules.Punctuation | PdfCore.PdfPunctuationFit.Narrowed, rules.MarkPairs, rules.BreaksAroundMarks);

            private PdfCore.PdfTextLineBreakRules WithPunctuation(PdfCore.PdfTextLineBreakRules? rules, PdfCore.PdfPunctuationFit punctuation,
                PdfCore.PdfMarkPairs pairs, bool breaksAroundMarks) {
                var key = (rules ?? PdfCore.PdfTextLineBreakRules.Default, punctuation, breaksAroundMarks, pairs);
                if (!_withPunctuation.TryGetValue(key, out PdfCore.PdfTextLineBreakRules? fitted)) {
                    fitted = key.Item1.WithPunctuation(punctuation);
                    _withPunctuation[key] = fitted = fitted.WithMarks(pairs, breaksAroundMarks);
                }
                return fitted;
            }

            private PdfCore.PdfTextLineBreakRules? ForDashes(string text, string? eastAsianLanguage, Func<bool> keepsLineStarts) {
                bool hasDash = text.Any(character => PdfCore.PdfTextLineBreakRules.Default.Dashes.IndexOf(character) >= 0);
                if (!hasDash && (_simplifiedChinese == null || text.Length == 0)) return null;
                if (_compressedPunctuation != null) return _compressedPunctuation;
                PdfCore.PdfTextLineBreakRules? rules = _simplifiedChinese == null ? _plain : GetNativeThemeEastAsianScript(eastAsianLanguage) switch {
                    "Hans" => _simplifiedChinese,
                    "Hant" => _traditionalChinese,
                    "Jpan" or "Hang" => _japaneseAndKorean,
                    _ => null
                };
                if (!hasDash && rules?.NotAtLineStart.IndexOf(text[0]) is not >= 0) return null;
                return rules == _plain || keepsLineStarts() ? rules : null;
            }

            internal static bool IsEastAsianFont(string? family, NativeFontMap? fonts = null) => !string.IsNullOrWhiteSpace(family) &&
                (fonts?.HasEastAsianCharset(family!) ?? (EastAsianFamilies.Contains(family!.Trim()) || ContainsEastAsianText(family)));

            // The first surrogate tells a supplementary ideograph; planes 2 and 3 hold nothing else.
            private static bool ContainsEastAsianText(string text) =>
                text.Any(character => character is >= '\u2E80' and <= '\uA4CF' or >= '\uAC00' and <= '\uD7A3' or >= '\uD840' and <= '\uD8BF' or
                    >= '\uF900' and <= '\uFAFF' or >= '\uFE30' and <= '\uFE6F' or >= '\uFF00' and <= '\uFFEF');
        }
    }
}
