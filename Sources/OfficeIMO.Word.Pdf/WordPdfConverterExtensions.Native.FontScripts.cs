namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        /// <summary>
        /// Lists a run's own font families in the order its text uses them. Word draws Latin text with the
        /// ascii and hAnsi fonts and turns to the East Asian or complex-script font only for characters of
        /// those scripts, or for every character of a run marked right-to-left or complex script.
        /// </summary>
        private static IEnumerable<string> EnumerateNativeParagraphOwnFontFamilies(WordParagraph paragraph) {
            OfficeXmlNode properties = GetNativeRunProperties(paragraph);
            OfficeXmlNode fonts = properties.WChild("rFonts");
            NativeRunScripts scripts = GetNativeRunScripts(paragraph.Text);
            bool complexRun = ReadNativeOnOff(properties.WChild("cs")) == true || ReadNativeOnOff(properties.WChild("rtl")) == true;
            bool eastAsianOnly = !scripts.Latin && (scripts.EastAsian || fonts.WAttr("hint") == "eastAsia");
            string? eastAsian = scripts.EastAsian || eastAsianOnly
                ? FirstNonWhiteSpace(ResolveNativeThemeFontFamily(paragraph._document, fonts.WAttr("eastAsiaTheme")), fonts.WAttr("eastAsia"))
                : null;
            string? complexScript = complexRun || scripts.ComplexScript
                ? FirstNonWhiteSpace(ResolveNativeThemeFontFamily(paragraph._document, fonts.WAttr("cstheme")), fonts.WAttr("cs"))
                : null;
            IEnumerable<string?> latin = EnumerateNativeLatinFontFamilies(paragraph._document, fonts);
            IEnumerable<string?> ordered = complexRun || (scripts.ComplexScript && !scripts.Latin)
                ? new[] { complexScript }.Concat(latin).Concat(new[] { eastAsian })
                : eastAsianOnly
                    ? new[] { eastAsian }.Concat(latin).Concat(new[] { complexScript })
                    : latin.Concat(new[] { eastAsian, complexScript });
            foreach (string? familyName in ordered) {
                if (!string.IsNullOrWhiteSpace(familyName)) yield return familyName!;
            }
        }

        private readonly record struct NativeRunScripts(bool Latin, bool EastAsian, bool ComplexScript);

        private static NativeRunScripts GetNativeRunScripts(string? text) {
            bool latin = false, eastAsian = false, complexScript = false;
            if (string.IsNullOrEmpty(text)) return default;
            foreach (char value in text!) {
                if (value < 0x0590) latin |= char.IsLetterOrDigit(value);
                else if (value <= 0x0DFF || value >= 0x0E00 && value <= 0x0EFF ||
                         value >= 0xFB1D && value <= 0xFDFF || value >= 0xFE70 && value <= 0xFEFF) complexScript = true;
                else if (value >= 0x1100 && value <= 0x11FF || value >= 0x2E80 && value <= 0xA4CF ||
                         value >= 0xAC00 && value <= 0xD7AF || value >= 0xF900 && value <= 0xFAFF ||
                         value >= 0xFE30 && value <= 0xFE4F || value >= 0xFF00 && value <= 0xFFEF) eastAsian = true;
                else latin |= char.IsLetterOrDigit(value);
            }
            return new NativeRunScripts(latin, eastAsian, complexScript);
        }
    }
}
