using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        // Word separates East Asian text from Latin letters and digits by a quarter of the character size.
        private const double NativeEastAsianTextSpacing = .25D;

        /// <summary>
        /// Word uses East Asian typography (line breaks between ideographs, and space between ideographs and Latin
        /// text) when the compatibility settings ask for East Asian layout or the document's default language is East
        /// Asian. Otherwise an unspaced stretch of ideographs is one word.
        /// </summary>
        private static bool UsesNativeEastAsianLayout(WordDocument document) {
            OfficeXmlNode settings = document.SettingsNode();
            if (settings.WChild("compat").WChild("useFELayout") is { Exists: true } option) return option.IsOn();
            return GetNativeThemeEastAsianScript(settings.WChild("themeFontLang").WAttr("eastAsia")) != null ||
                GetNativeThemeEastAsianScript(document.StylesNode().WChild("docDefaults").WChild("rPrDefault")
                    .WChild("rPr").WChild("lang").WAttr("eastAsia")) != null;
        }

        /// <summary>
        /// States the direction of every run once the paragraph is right-to-left or a run is marked so. Word orders text by these
        /// marks: a run without one reads left-to-right, whatever its letters.
        /// </summary>
        private static List<PdfCore.PdfTextRun> StateNativeTextDirections(WordParagraph paragraph, List<PdfCore.PdfTextRun> runs) {
            runs = JoinNativeArabicLetters(runs);
            bool rightToLeft = IsNativeBiDiParagraph(paragraph);
            if (!rightToLeft && !runs.Any(run => run.Embedding.HasValue)) return runs;
            foreach (PdfCore.PdfTextRun run in runs)
                if (run.InlineElement == null) run.Embedding = new PdfCore.PdfTextEmbedding(run.Embedding?.RightToLeft == true, rightToLeft);
            return runs;
        }

        /// <summary>Arabic letters connect across runs of the same format, so a word that editing split is set as one.</summary>
        private static List<PdfCore.PdfTextRun> JoinNativeArabicLetters(List<PdfCore.PdfTextRun> runs) {
            static bool IsArabic(char character) => character is >= '\u0600' and <= '\u08FF';
            static bool Connects(PdfCore.PdfTextRun previous, PdfCore.PdfTextRun run) =>
                previous.InlineElement == null && run.InlineElement == null && previous.Text.Length > 0 && run.Text.Length > 0 &&
                IsArabic(previous.Text[previous.Text.Length - 1]) && IsArabic(run.Text[0]) && CanMergeNativeCellTextRuns(previous, run);
            List<PdfCore.PdfTextRun>? joined = null;
            for (int start = 0, end; start < runs.Count; start = end) {
                for (end = start + 1; end < runs.Count && Connects(runs[end - 1], runs[end]); end++) { }
                if (end - start > 1) {
                    joined ??= runs.GetRange(0, start);
                    joined.Add(WithNativeCellText(runs[start], string.Concat(runs.Skip(start).Take(end - start).Select(run => run.Text))));
                } else joined?.Add(runs[start]);
            }
            return joined ?? runs;
        }

        /// <summary>Adds the space of autoSpaceDE (letters) and autoSpaceDN (digits) where East Asian and Latin text meet.</summary>
        private static List<PdfCore.PdfTextRun> ApplyNativeEastAsianSpacing(WordParagraph paragraph, List<PdfCore.PdfTextRun> runs,
            NativeDocumentDefaults nativeDefaults, NativeTableStyleDefaults? table = null) {
            if (!runs.Any(run => run.InlineElement == null && ContainsNativeIdeograph(run.Text)) ||
                !UsesNativeEastAsianLayout(paragraph._document)) return runs;
            if (ReadNativeOnOff(paragraph._document.SettingsNode().WChild("compat").WChild("balanceSingleByteDoubleByteWidth")) == true)
                runs = DoubleNativeEastAsianCharacterSpacing(runs);
            NativeParagraphSpacing spacing = ResolveNativeParagraphSpacing(paragraph, GetNativeParagraphStyleDefaults(paragraph), nativeDefaults, table);
            bool letters = spacing.AutoSpaceLetters ?? true;
            bool digits = spacing.AutoSpaceDigits ?? true;
            if (!letters && !digits) return runs;

            var result = new List<PdfCore.PdfTextRun>(runs.Count);
            string? previous = null;
            // Runs without text, such as a paragraph mark's strut, can follow the run that takes the space.
            int previousIndex = -1;
            foreach (PdfCore.PdfTextRun run in runs) {
                if (run.InlineElement != null) {
                    previous = null;
                    result.Add(run);
                    continue;
                }
                string text = run.Text;
                if (string.IsNullOrEmpty(text)) {
                    result.Add(run);
                    continue;
                }
                if (previous != null && TakesSpace(previous, previous.Length, text, 0)) {
                    PdfCore.PdfTextRun last = result[previousIndex];
                    result.RemoveAt(previousIndex);
                    InsertSpaced(previousIndex, last, last.Text);
                }
                int start = 0;
                for (int index = NativeCharacterLength(text, 0); index < text.Length; index += NativeCharacterLength(text, index)) {
                    if (!TakesSpace(text, index, text, index)) continue;
                    InsertSpaced(result.Count, run, text.Substring(start, index - start));
                    start = index;
                }
                result.Add(start == 0 ? run : run.WithText(text.Substring(start)));
                previous = text;
                previousIndex = result.Count - 1;
            }
            return result;

            // Compares the character that ends at one position with the one that starts at the other.
            bool TakesSpace(string before, int end, string after, int start) {
                int left = NativeCodePoint(before, NativeLastCharacterStart(before, end)), right = NativeCodePoint(after, start);
                int latin = IsNativeIdeographOrKana(left) ? right : IsNativeIdeographOrKana(right) ? left : 0;
                return latin is >= '0' and <= '9' ? digits : letters && latin < 0x0530 && char.IsLetter((char)latin);
            }

            // The space follows the text's last character.
            void InsertSpaced(int index, PdfCore.PdfTextRun run, string text) {
                int last = NativeLastCharacterStart(text, text.Length);
                if (last > 0) result.Insert(index++, run.WithText(text.Substring(0, last)));
                double fontSize = run.FontSize?.ToPoints() ?? nativeDefaults.FontSize;
                PdfCore.PdfTextRun spaced = run.WithText(text.Substring(last)).WithCharacterSpacing(
                    global::OfficeIMO.OfficeLength.Points(run.CharacterSpacing.ToPoints() + fontSize * NativeEastAsianTextSpacing));
                spaced.LineBreakRules = (spaced.LineBreakRules ?? PdfCore.PdfTextLineBreakRules.Default).EndingWithGap;
                result.Insert(index, spaced);
            }
        }

        /// <summary>
        /// Balancing single and double byte characters counts an East Asian character as two, so it takes the run's
        /// character spacing twice.
        /// </summary>
        private static List<PdfCore.PdfTextRun> DoubleNativeEastAsianCharacterSpacing(List<PdfCore.PdfTextRun> runs) {
            if (!runs.Any(run => run.InlineElement == null && run.CharacterSpacing.ToPoints() != 0D && ContainsNativeIdeograph(run.Text))) return runs;
            var result = new List<PdfCore.PdfTextRun>(runs.Count);
            foreach (PdfCore.PdfTextRun run in runs) {
                if (run.InlineElement != null || run.CharacterSpacing.ToPoints() == 0D || !ContainsNativeIdeograph(run.Text)) {
                    result.Add(run);
                    continue;
                }
                for (int start = 0, end; start < run.Text.Length; start = end) {
                    bool wide = IsNativeIdeographOrKana(NativeCodePoint(run.Text, start));
                    for (end = start + NativeCharacterLength(run.Text, start);
                         end < run.Text.Length && IsNativeIdeographOrKana(NativeCodePoint(run.Text, end)) == wide;) end += NativeCharacterLength(run.Text, end);
                    PdfCore.PdfTextRun part = run.WithText(run.Text.Substring(start, end - start));
                    result.Add(wide ? part.WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(run.CharacterSpacing.ToPoints() * 2D)) : part);
                }
            }
            return result;
        }

        private static bool ContainsNativeIdeograph(string? text) {
            if (text == null) return false;
            for (int index = 0; index < text.Length; index += NativeCharacterLength(text, index))
                if (IsNativeIdeographOrKana(NativeCodePoint(text, index))) return true;
            return false;
        }

        private static int NativeLastCharacterStart(string text, int end) =>
            end > 1 && char.IsSurrogatePair(text, end - 2) ? end - 2 : end - 1;

        // The supplementary planes 2 and 3 hold ideographs only.
        private static bool IsNativeIdeographOrKana(int value) =>
            value is >= 0x20000 and <= 0x3FFFF ||
            value >= '\u2E80' && value <= '\u2FDF' || value is '\u3005' or '\u3007' || value >= '\u3041' && value <= '\u30FF' && value != '\u30FB' ||
            value >= '\u31F0' && value <= '\u31FF' || value >= '\u3400' && value <= '\u9FFF' || value >= '\uF900' && value <= '\uFAFF';
    }
}
