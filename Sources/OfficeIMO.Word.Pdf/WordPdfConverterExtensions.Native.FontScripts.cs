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
            bool hasComplexScriptFont = !string.IsNullOrWhiteSpace(fonts.WAttr("cs")) || !string.IsNullOrWhiteSpace(fonts.WAttr("cstheme"));
            bool complexRun = hasComplexScriptFont && IsNativeComplexScriptRun(paragraph, properties);
            bool eastAsianOnly = !scripts.Latin && (scripts.EastAsian || fonts.WAttr("hint") == "eastAsia");
            string? eastAsian = scripts.EastAsian || eastAsianOnly
                ? FirstNonWhiteSpace(ResolveNativeThemeScriptFontFamily(paragraph._document, fonts.WAttr("eastAsiaTheme"), "ea"), fonts.WAttr("eastAsia"))
                : null;
            string? complexScript = complexRun || scripts.ComplexScript
                ? FirstNonWhiteSpace(ResolveNativeThemeScriptFontFamily(paragraph._document, fonts.WAttr("cstheme"), "cs"), fonts.WAttr("cs"))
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

        /// <summary>
        /// A run is complex script when its effective cs or rtl setting is on. Each setting is resolved on
        /// its own through the document defaults, the paragraph style, the character style and the run.
        /// </summary>
        private static bool IsNativeComplexScriptRun(WordParagraph run, OfficeXmlNode properties) =>
            ResolveNativeRunOnOff(run, properties, "cs") || ResolveNativeRunOnOff(run, properties, "rtl");

        private static bool ResolveNativeRunOnOff(WordParagraph run, OfficeXmlNode properties, string name) =>
            ResolveNativeRunOnOffValue(run, properties, name) == true;

        /// <summary>Resolves a run toggle through direct formatting, character styles, paragraph styles and defaults; null when none sets it.</summary>
        private static bool? ResolveNativeRunOnOffValue(WordParagraph run, OfficeXmlNode properties, string name) {
            if (ReadNativeOnOff(properties.WChild(name)) is bool direct) return direct;
            bool? value = ReadNativeOnOff(WordStyleCatalog.For(run._document).DocumentDefaultsNode()
                .WChild("rPrDefault").WChild("rPr").WChild(name));
            foreach (OfficeXmlNode style in GetNativeParagraphStyleChain(run._document, WordRunFormatting.GetParagraphStyleId(run)))
                value = ReadNativeOnOff(style.WChild("rPr").WChild(name)) ?? value;
            foreach (OfficeXmlNode style in GetNativeCharacterStyleChain(run._document, properties.WChild("rStyle").WVal()))
                value = ReadNativeOnOff(style.WChild("rPr").WChild(name)) ?? value;
            return value;
        }

        /// <summary>Resolves a theme font reference to the theme's face for one script: ea for East Asian, cs for complex script.</summary>
        private static string? ResolveNativeThemeScriptFontFamily(WordDocument? document, string? themeValue, string script) {
            if (string.IsNullOrWhiteSpace(themeValue)) return null;
            OfficeXmlNode fontScheme = document.ThemeNode().Child(WordXml.A, "themeElements").Child(WordXml.A, "fontScheme");
            if (fontScheme.IsNone) return null;
            string normalized = NormalizeNativeFontFamily(themeValue!);
            string? collection = normalized.StartsWith("major", StringComparison.OrdinalIgnoreCase) ? "majorFont"
                : normalized.StartsWith("minor", StringComparison.OrdinalIgnoreCase) ? "minorFont" : null;
            return collection == null ? null : fontScheme.Child(WordXml.A, collection).Child(WordXml.A, script).Attr("typeface");
        }

        private readonly record struct NativeRunScripts(bool Latin, bool EastAsian, bool ComplexScript);

        private static NativeRunScripts GetNativeRunScripts(string? text) {
            bool latin = false, eastAsian = false, complexScript = false;
            if (string.IsNullOrEmpty(text)) return default;
            for (int index = 0; index < text!.Length; index++) {
                char value = text[index];
                if (char.IsHighSurrogate(value) && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1])) {
                    // Ideographs beyond the basic plane (U+20000 to U+3FFFF) are East Asian; other supplementary characters are neither script.
                    int codePoint = char.ConvertToUtf32(value, text[++index]);
                    eastAsian |= codePoint >= 0x20000 && codePoint <= 0x3FFFF;
                    continue;
                }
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
