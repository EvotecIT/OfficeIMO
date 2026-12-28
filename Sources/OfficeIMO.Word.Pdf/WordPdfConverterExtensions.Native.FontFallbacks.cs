using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        // A declaration overrides one logical slot; the other slot still inherits. An East Asian font a theme
        // leaves empty is an empty name, which Word draws with its substitute instead of an inherited font.
        // Availability is decided by the existing PDF font/resource policy.
        private readonly record struct NativeRunFontFamilies(string? Ascii, string? HighAnsi, string? EastAsia = null) {
            public string? Primary => Ascii;
            public NativeRunFontFamilies Inherit(NativeRunFontFamilies inherited) =>
                new(Ascii ?? inherited.Ascii, HighAnsi ?? inherited.HighAnsi, EastAsia ?? inherited.EastAsia);

            // Formatting that names only an hAnsi font leaves ASCII text in the ascii font it inherits.
            public IEnumerable<string> Enumerate() {
                if (Ascii == null) yield break;
                yield return Ascii;
                if (HighAnsi != null) yield return HighAnsi;
            }
        }

        private static NativeRunFontFamilies GetNativeRunFontFamilies(WordDocument? document, OfficeXmlNode fonts) =>
            fonts.IsNone ? default : new(
                FirstNonWhiteSpace(ResolveNativeThemeFontFamily(document, fonts.WAttr("asciiTheme")), ReadNativeFontSlotName(fonts.WAttr("ascii"))),
                FirstNonWhiteSpace(ResolveNativeThemeFontFamily(document, fonts.WAttr("hAnsiTheme")), ReadNativeFontSlotName(fonts.WAttr("hAnsi"))),
                string.IsNullOrWhiteSpace(fonts.WAttr("eastAsiaTheme")) ? FirstNonWhiteSpace(fonts.WAttr("eastAsia"))
                    : ResolveNativeThemeScriptFontFamily(document, fonts.WAttr("eastAsiaTheme"), "ea") ?? string.Empty);

        // Word substitutes this face for a font name it cannot match.
        private const string NativeUnmatchedFontSubstitute = "Cambria";

        /// <summary>
        /// Word reads a font slot as one font name. A name copied from a CSS font list that starts with a
        /// quoted family matches no installed font, so Word draws it with its substitute face.
        /// </summary>
        private static string? ReadNativeFontSlotName(string? value) {
            if (string.IsNullOrWhiteSpace(value)) return value;
            char first = value!.TrimStart()[0];
            return first == '"' || first == '\'' ? NativeUnmatchedFontSubstitute : value;
        }

        private static IEnumerable<string> EnumerateNativeFontFamilies(string? primary, NativeRunFontFamilies families) =>
            families.Primary != null ? families.Enumerate() :
                (string.IsNullOrWhiteSpace(primary) ? Array.Empty<string>() : new[] { primary! });

        private static IEnumerable<string> EnumerateNativeStyleFontFamilies(
            NativeCharacterStyleDefaults character, NativeParagraphStyleDefaults paragraph,
            NativeTableRunStyleDefaults table, NativeDocumentDefaults document, bool includeDocument = true) =>
            EnumerateNativeFontFamilies(character.FontFamily, character.FontFamilies)
                .Concat(EnumerateNativeFontFamilies(paragraph.FontFamily, paragraph.FontFamilies))
                .Concat(EnumerateNativeFontFamilies(table.FontFamily, table.FontFamilies))
                .Concat(includeDocument ? EnumerateNativeFontFamilies(document.FontFamily, document.FontFamilies) : Array.Empty<string>());

        private static void RegisterNativeFontCandidates(
            IEnumerable<string> families, PdfCore.PdfCreateOptions options, HashSet<string> registeredFamilies,
            HashSet<PdfCore.PdfStandardFont> registeredSlots, bool allowSystemFontEmbedding, NativeFontMap map) {
            foreach (string family in families) {
                RegisterNativeFontCandidate(family, options, registeredFamilies, registeredSlots, allowSystemFontEmbedding, map);
                if (map.TryGetFontSlot(family, out _) || map.TryGetNamedFontFamily(family, out _)) return;
            }
        }
    }
}
