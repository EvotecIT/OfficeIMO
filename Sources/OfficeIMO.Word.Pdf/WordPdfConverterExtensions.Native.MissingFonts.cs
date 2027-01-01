using System.Globalization;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        // PANOSE classifications, from the fonts themselves, of the text faces Windows and Office install.
        private static readonly (string Family, byte[] Panose)[] NativePanoseCandidates = {
            ("Segoe UI", new byte[] { 2, 11, 5, 2, 4, 2, 4, 2, 2, 3 }), ("Arial", new byte[] { 2, 11, 6, 4, 2, 2, 2, 2, 2, 4 }),
            ("Calibri", new byte[] { 2, 15, 5, 2, 2, 2, 4, 3, 2, 4 }),
            ("Times New Roman", new byte[] { 2, 2, 6, 3, 5, 4, 5, 2, 3, 4 }), ("Cambria", new byte[] { 2, 4, 5, 3, 5, 4, 6, 3, 2, 4 })
        };

        // Word draws a font its font table does not describe with Cambria.
        private static readonly string[] NativeUndescribedFontSubstitutes = { "Cambria" };

        // Word knows Palatino by name, whatever the font table says about it, and draws it with an installed Palatino face.
        private static readonly string[] NativePalatinoSubstitutes = { "Book Antiqua", "Palatino Linotype" };

        // Fonts Word knows by name, whatever the font table says about them.
        private static readonly Dictionary<string, string[]> NativeKnownFontSubstitutes = new(StringComparer.OrdinalIgnoreCase) {
            ["Palatino"] = NativePalatinoSubstitutes,
            ["Myriad Pro"] = new[] { "Segoe UI" }, ["Lucida Grande"] = new[] { "Segoe UI" }, ["Droid Sans"] = new[] { "Segoe UI" },
            ["Geneva"] = new[] { "Arial" }, ["Helvetica Neue"] = new[] { "Arial" }, ["Liberation Sans"] = new[] { "Arial" },
            ["HelveticaNeueLT Pro 55 Roman"] = new[] { "Arial" }, ["Futura"] = new[] { "Century Gothic" },
            ["New York"] = new[] { "Times New Roman" }, ["Liberation Serif"] = new[] { "Times New Roman" },
            ["DejaVu Sans"] = new[] { "Verdana" }, ["Proxima Nova"] = new[] { "Tahoma" },
            ["Helvetica Light"] = new[] { "Arial Nova Light", "Calibri" }, ["Helvetica Neue Light"] = new[] { "Arial Nova Light", "Calibri" }
        };

        // Word knows these faces by the beginning of the name: Helvetica Neue Medium, ArialNarrow and Times Ten are all drawn this way.
        private static readonly (string Beginning, string[] Families)[] NativeKnownFontBeginnings = {
            ("Arial", new[] { "Arial" }), ("Helvetica", new[] { "Arial" }), ("Times", new[] { "Times New Roman" }),
            ("Courier", new[] { "Courier New" }), ("Futura", new[] { "Century Gothic" }), ("Palatino", NativePalatinoSubstitutes)
        };

        /// <summary>
        /// The font Word draws a family with although a font of that name can be installed, or null for any other family. macOS has
        /// a Courier and a Times of its own, which Word leaves aside.
        /// </summary>
        private static string? GetNativeReplacedFont(string familyName) =>
            string.Equals(familyName, "Courier", StringComparison.OrdinalIgnoreCase) ? "Courier New"
                : string.Equals(familyName, "Times", StringComparison.OrdinalIgnoreCase) ? "Times New Roman" : null;

        // The names Windows gives the character sets of Times New Roman. Word doesn't know any other name that begins with the whole family.
        private static readonly string[] NativeCharacterSetNames = { "CE", "CYR", "Greek", "Tur", "Baltic" };

        /// <summary>The fonts Word draws a font with that it knows by name, or null for any other font.</summary>
        private static string[]? GetNativeKnownSubstitutes(string? familyName) {
            string name = familyName?.Trim() ?? string.Empty;
            if (NativeKnownFontSubstitutes.TryGetValue(name, out string[]? known)) return known;
            const string times = "Times New Roman ";
            if (name.StartsWith(times, StringComparison.OrdinalIgnoreCase) &&
                !NativeCharacterSetNames.Contains(name.Substring(times.Length), StringComparer.OrdinalIgnoreCase)) return null;
            foreach ((string beginning, string[] families) in NativeKnownFontBeginnings)
                if (name.Length > beginning.Length && name.StartsWith(beginning, StringComparison.OrdinalIgnoreCase)) return families;
            return null;
        }

        /// <summary>
        /// The family of a font named by the PostScript name of one of its faces, such as Arial-BoldMT, or null for any other name.
        /// Word reads only the family from it: the text is bold or italic when its own formatting says so.
        /// </summary>
        private static string? GetNativePostScriptFamily(string familyName) {
            string name = familyName.Trim();
            int hyphen = name.IndexOf('-');
            if (hyphen <= 0 || name.IndexOf(' ') >= 0) return null;
            string face = name.Substring(hyphen + 1);
            if (face.EndsWith("MT", StringComparison.Ordinal)) face = face.Substring(0, face.Length - 2);
            if (face is not ("Bold" or "Italic" or "BoldItalic" or "Oblique" or "BoldOblique" or "Regular" or "Light")) return null;
            return GetNativeKnownSubstitutes(name)?[0] ?? name.Substring(0, hyphen);
        }

        /// <summary>The one name of a character set that Word draws only ANSI characters with; every other character is drawn with Calibri.</summary>
        private const string NativeAnsiOnlyFont = "Times New Roman CYR";
        private const string NativeBeyondAnsiFont = "Calibri";

        private static bool IsNativeAnsiCharacter(int codePoint) => codePoint <= 0xFF ||
            "\u20AC\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u017D\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u017E\u0178"
                .Any(character => character == codePoint);

        /// <summary>
        /// The fonts Word draws a missing Latin font with when its font-table entry names no alternate: Cambria for a font recorded as a
        /// serif face, and Calibri for any other. A font of a single alphabet takes the faces closest to its PANOSE classification.
        /// </summary>
        private static IReadOnlyList<string> GetNativeLatinSubstitutes(OfficeXmlNode font) {
            // Word draws Geneva with Segoe UI Symbol, whose letters are those of Segoe UI, when the font table lists the characters it holds.
            if (font.WAttr("name") == "Geneva" && font.WChild("sig").Exists) return new[] { "Segoe UI" };
            if (GetNativeKnownSubstitutes(font.WAttr("name")) is { } known) return known;
            // An entry that repeats the font's own name as its alternate names none.
            string? alternate = font.WChild("altName").WVal();
            bool namesAlternate = !string.IsNullOrWhiteSpace(alternate) &&
                !string.Equals(NormalizeNativeFontFamily(alternate!), NormalizeNativeFontFamily(font.WAttr("name") ?? string.Empty), StringComparison.OrdinalIgnoreCase);
            // Word leaves the classification of a font recorded with the Macintosh character set aside.
            if (font.WChild("charset").WAttr("val") == "4D" && !font.WChild("altName").Exists &&
                font.WChild("family").WVal() is null or "auto" or "swiss")
                return new[] { "Calibri" };
            // An Arabic font is drawn by its family, whatever characters it declares.
            if (font.WChild("charset").WAttr("val") == "B2" && !namesAlternate)
                return GetNativeRightToLeftFamilyFaces(font.WChild("family").WVal(), hebrew: false);
            if (namesAlternate || font.WChild("pitch").WVal() == "fixed" ||
                !IsNativeAlphabeticCharset(font.WChild("charset").WAttr("val"))) return Array.Empty<string>();
            if (GetNativeScriptFaces(font.WChild("sig"), font.WChild("family").WVal()) is { } scriptFaces) return scriptFaces;
            if (font.WChild("charset").WAttr("val") is null or "00" or "01")
                return font.WChild("family").WVal() == "roman" ? NativeUndescribedFontSubstitutes : new[] { "Calibri" };
            if (ReadNativeTextPanose(font.WChild("panose1").WVal()) is { } panose) {
                return NativePanoseCandidates.Where(candidate => candidate.Panose[1] >= 11 == panose[1] >= 11)
                    .OrderBy(candidate => GetNativePanoseDistance(candidate.Panose, panose))
                    .Select(candidate => candidate.Family).ToArray();
            }
            return font.WChild("family").WVal() is null or "auto" or "swiss" ? new[] { "Calibri" } : Array.Empty<string>();
        }

        // The Unicode ranges of a font signature for scripts that one Windows face is made for, with that face.
        private static readonly (string Word, uint Ranges, string[] Families)[] NativeScriptFaces = {
            ("usb0", 0x00008000, new[] { "Mangal", "Nirmala UI" }),
            // Bengali, Gurmukhi, Gujarati, Oriya, Tamil, Kannada and Malayalam.
            ("usb0", 0x00DF0000, new[] { "Nirmala UI" }), ("usb0", 0x02000000, new[] { "DokChampa", "Leelawadee UI" }),
            ("usb2", 0x00000040, new[] { "Microsoft Himalaya" }), ("usb2", 0x00000080, new[] { "Segoe UI Historic" }),
            ("usb2", 0x00000100, new[] { "MV Boli" }), ("usb2", 0x00000400, new[] { "Myanmar Text" }),
            ("usb2", 0x00001000, new[] { "Gadugi" }), ("usb2", 0x00010000, new[] { "Khmer UI", "Leelawadee UI" }),
            ("usb2", 0x00020000, new[] { "Mongolian Baiti" }), ("usb2", 0x00080000, new[] { "Microsoft Yi Baiti" })
        };

        /// <summary>
        /// The faces Word draws all the text of a missing font with, Latin letters included, when the signature in its font-table
        /// entry declares the characters of one of these scripts. Returns null for a font of none of them or of several.
        /// </summary>
        private static string[]? GetNativeScriptFaces(OfficeXmlNode signature, string? family) {
            if (GetNativeRightToLeftFaces(signature, family) is { } rightToLeft) return rightToLeft;
            string[]? result = null;
            foreach ((string word, uint ranges, string[] families) in NativeScriptFaces) {
                if (!uint.TryParse(signature.WAttr(word), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out uint declared) ||
                    (declared & ranges) == 0) continue;
                if (result != null) return null;
                result = families;
            }
            return result;
        }

        // Word draws a font with a Hebrew or Arabic code page by its family, whatever characters it declares. A font that has the
        // Central European, Cyrillic, Greek and Turkish code pages too is a general text font, and one of an East Asian or symbol page is neither.
        private static string[]? GetNativeRightToLeftFaces(OfficeXmlNode signature, string? family) {
            const uint hebrew = 0x20, arabic = 0x40, general = 0x1E, eastAsianOrSymbol = 0x803E0000;
            if (!uint.TryParse(signature.WAttr("csb0"), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out uint declared) ||
                (declared & (hebrew | arabic)) == 0 || (declared & general) == general || (declared & eastAsianOrSymbol) != 0) return null;
            return GetNativeRightToLeftFamilyFaces(family, (declared & hebrew) != 0);
        }

        private static string[] GetNativeRightToLeftFamilyFaces(string? family, bool hebrew) =>
            family switch {
                "roman" => hebrew ? new[] { "Times New Roman" } : new[] { "Sakkal Majalla", "Times New Roman" },
                "modern" => new[] { "Tahoma" },
                _ => new[] { "Arial" }
            };

        // ANSI and default, then the Greek, Turkish, Vietnamese, Baltic, Cyrillic and Central European
        // sets, which name such fonts as Times New Roman CYR: text faces that the classification describes.
        private static bool IsNativeAlphabeticCharset(string? value) =>
            value is null or "00" or "01" or "A1" or "A2" or "A3" or "BA" or "CC" or "EE";

        // Family kind 2 is Latin text, and serif styles 2 to 15 say whether it has serifs (up to 10) or not.
        private static byte[]? ReadNativeTextPanose(string? value) {
            if (value == null || value.Length != 20) return null;
            var digits = new byte[10];
            for (int index = 0; index < digits.Length; index++) {
                if (!byte.TryParse(value.Substring(index * 2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture,
                    out digits[index])) return null;
            }
            return digits[0] == 2 && digits[1] >= 2 && digits[1] <= 15 ? digits : null;
        }

        private static int GetNativePanoseDistance(byte[] candidate, byte[] wanted) {
            int distance = 0;
            for (int index = 1; index < wanted.Length; index++) {
                // Zero means "any" and one "no fit", so neither says how the face looks.
                if (wanted[index] < 2) continue;
                int difference = candidate[index] - wanted[index];
                distance += difference * difference;
            }
            return distance;
        }
    }
}
