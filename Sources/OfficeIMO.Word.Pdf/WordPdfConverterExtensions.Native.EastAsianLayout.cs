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
            char previous = '\0';
            // Runs without text, such as a paragraph mark's strut, can follow the run that takes the space.
            int previousIndex = -1;
            foreach (PdfCore.PdfTextRun run in runs) {
                if (run.InlineElement != null) {
                    previous = '\0';
                    result.Add(run);
                    continue;
                }
                string text = run.Text;
                if (string.IsNullOrEmpty(text)) {
                    result.Add(run);
                    continue;
                }
                if (TakesSpace(previous, text[0])) {
                    PdfCore.PdfTextRun last = result[previousIndex];
                    result.RemoveAt(previousIndex);
                    InsertSpaced(previousIndex, last, last.Text);
                }
                int start = 0;
                for (int index = 1; index < text.Length; index++) {
                    if (!TakesSpace(text[index - 1], text[index])) continue;
                    InsertSpaced(result.Count, run, text.Substring(start, index - start));
                    start = index;
                }
                result.Add(start == 0 ? run : run.WithText(text.Substring(start)));
                previous = text[text.Length - 1];
                previousIndex = result.Count - 1;
            }
            return result;

            bool TakesSpace(char left, char right) {
                char latin = IsNativeIdeographOrKana(left) ? right : IsNativeIdeographOrKana(right) ? left : '\0';
                return latin is >= '0' and <= '9' ? digits : letters && latin < '\u0530' && char.IsLetter(latin);
            }

            // The space follows the text's last character.
            void InsertSpaced(int index, PdfCore.PdfTextRun run, string text) {
                if (text.Length > 1) result.Insert(index++, run.WithText(text.Substring(0, text.Length - 1)));
                double fontSize = run.FontSize?.ToPoints() ?? nativeDefaults.FontSize;
                result.Insert(index, run.WithText(text.Substring(text.Length - 1)).WithCharacterSpacing(
                    global::OfficeIMO.OfficeLength.Points(run.CharacterSpacing.ToPoints() + fontSize * NativeEastAsianTextSpacing)));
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
                    bool wide = IsNativeIdeographOrKana(run.Text[start]);
                    for (end = start + 1; end < run.Text.Length && IsNativeIdeographOrKana(run.Text[end]) == wide;) end++;
                    PdfCore.PdfTextRun part = run.WithText(run.Text.Substring(start, end - start));
                    result.Add(wide ? part.WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(run.CharacterSpacing.ToPoints() * 2D)) : part);
                }
            }
            return result;
        }

        private static bool ContainsNativeIdeograph(string? text) {
            if (text == null) return false;
            foreach (char value in text) if (IsNativeIdeographOrKana(value)) return true;
            return false;
        }

        private static bool IsNativeIdeographOrKana(char value) =>
            value >= '\u2E80' && value <= '\u2FDF' || value is '\u3005' or '\u3007' || value >= '\u3041' && value <= '\u30FF' && value != '\u30FB' ||
            value >= '\u31F0' && value <= '\u31FF' || value >= '\u3400' && value <= '\u9FFF' || value >= '\uF900' && value <= '\uFAFF';
    }
}
