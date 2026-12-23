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
                ? FirstNonWhiteSpace(ResolveNativeThemeScriptFontFamily(paragraph._document, fonts.WAttr("cstheme"), "cs"), fonts.WAttr("cs"),
                    GetNativeMissingDefaultsComplexScriptFont(paragraph))
                : null;
            IEnumerable<string?> latin = EnumerateNativeRunFontFamilies(paragraph._document, fonts);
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
        /// The complex-script font of Word's own blank document, for a document without docDefaults whose styles name none.
        /// </summary>
        private static string? GetNativeMissingDefaultsComplexScriptFont(WordParagraph run) {
            if (run._document.SourceFormat == WordFileFormat.Doc || WordStyleCatalog.For(run._document).DocumentDefaultsNode().Exists) return null;
            return GetNativeParagraphStyleChain(run._document, WordRunFormatting.GetParagraphStyleId(run))
                .Concat(GetNativeCharacterStyleChain(run._document, GetNativeRunProperties(run).WChild("rStyle").WVal()))
                .Select(style => style.WChild("rPr").WChild("rFonts"))
                .Any(fonts => fonts.WAttr("cs") != null || fonts.WAttr("cstheme") != null) ? null : NativeMissingDefaultsComplexScriptFont;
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
            if (collection == null) return null;
            OfficeXmlNode fonts = fontScheme.Child(WordXml.A, collection);
            string? typeface = fonts.Child(WordXml.A, script).Attr("typeface");
            if (!string.IsNullOrWhiteSpace(typeface)) return typeface;
            // A theme leaves its East Asian and complex-script faces empty and lists one face per script; the
            // document's theme language for that script picks among them.
            OfficeXmlNode languages = document.SettingsNode().WChild("themeFontLang");
            string? language = script == "ea" ? GetNativeThemeEastAsianScript(languages.WAttr("eastAsia"))
                : GetNativeThemeComplexScript(languages.WAttr("bidi"));
            return language == null ? null : fonts.Elements(WordXml.A, "font")
                .FirstOrDefault(font => font.Attr("script") == language).Attr("typeface");
        }

        private static string? GetNativeThemeEastAsianScript(string? language) {
            if (string.IsNullOrWhiteSpace(language)) return null;
            string tag = language!.Trim().ToLowerInvariant();
            if (tag.StartsWith("ja", StringComparison.Ordinal)) return "Jpan";
            if (tag.StartsWith("ko", StringComparison.Ordinal)) return "Hang";
            if (!tag.StartsWith("zh", StringComparison.Ordinal)) return null;
            return tag is "zh-tw" or "zh-hk" or "zh-mo" || tag.StartsWith("zh-hant", StringComparison.Ordinal) ? "Hant" : "Hans";
        }

        // Arabic is Word's complex-script language when a document names none.
        private static string? GetNativeThemeComplexScript(string? language) {
            string tag = string.IsNullOrWhiteSpace(language) ? "ar" : language!.Trim().ToLowerInvariant().Split('-')[0];
            return tag switch {
                "ar" or "fa" or "ur" or "ps" or "sd" => "Arab", "he" or "yi" => "Hebr", "th" => "Thai",
                "hi" or "mr" or "ne" or "sa" => "Deva", "bn" or "as" => "Beng", "ta" => "Taml", "te" => "Telu",
                "gu" => "Gujr", "kn" => "Knda", "ml" => "Mlym", "pa" => "Guru", "or" => "Orya", "si" => "Sinh",
                "km" => "Khmr", "lo" => "Laoo", "dv" => "Thaa", "syr" => "Syrc", _ => null
            };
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
