using System.Text;

namespace OfficeIMO.Drawing;

/// <summary>Normalizes legacy symbol-font list markers for Unicode text renderers.</summary>
/// <remarks>
/// Word stores symbol-font markers as single-byte codes (for example <c>§</c> in Wingdings), either
/// directly or in the U+F020–U+F0FF private-use range. Word draws the glyph at that code in the symbol
/// font. Unicode renderers draw the equivalent Unicode character in the paragraph's text font instead,
/// so output never depends on a symbol font being installed and never encodes a code the font lacks.
/// </remarks>
internal static class OfficeTextListMarkerNormalizer {
    private const string FallbackBullet = "\u2022";

    // Adobe Symbol encoding, limited to the codes Word and other producers use for markers.
    private static readonly Dictionary<int, string> SymbolGlyphs = new() {
        [0x2A] = "\u2217", [0x2D] = "\u2212", [0x6F] = "\u03bf",
        [0xA7] = "\u2663", [0xA8] = "\u2666", [0xA9] = "\u2665", [0xAA] = "\u2660",
        [0xAE] = "\u2192", [0xB0] = "\u00b0", [0xB7] = "\u2022", [0xD7] = "\u22c5",
        [0xDE] = "\u21d2", [0xE0] = "\u25ca"
    };

    internal static (string Marker, bool UseTextFont) Normalize(string marker, string? fontFamily) {
        string trimmed = marker.Trim();
        if (trimmed.Length == 0) return (string.Empty, false);
        bool symbol = string.Equals(fontFamily, "Symbol", StringComparison.OrdinalIgnoreCase);
        bool dingbats = OfficeSymbolFontEncoding.IsKnown(fontFamily);
        if (!symbol && !dingbats && !IsUnmappedSymbolFont(fontFamily)) {
            // A private-use code outside a known symbol font still means a symbol glyph.
            return trimmed == "\uf0b7" ? ("\u2022", true) : (marker, false);
        }

        var builder = new StringBuilder(trimmed.Length);
        foreach (char character in trimmed) {
            int code = character >= 0xF020 && character <= 0xF0FF ? character - 0xF000 : character;
            if (code > 0xFF) {
                // Characters beyond the single-byte symbol range are already Unicode.
                builder.Append(character);
            } else if (symbol && SymbolGlyphs.TryGetValue(code, out string? glyph)) {
                builder.Append(glyph);
            } else if (dingbats && (trimmed.Length == 1 || code > '@') &&
                OfficeSymbolFontEncoding.TryGetScalar(fontFamily, code, out int scalar) && scalar <= char.MaxValue) {
                // Symbols beyond the basic plane are left out: text fonts rarely have them.
                builder.Append((char)scalar);
            } else if (trimmed.Length == 1) {
                // A single symbol-font code is a bullet glyph with no portable
                // meaning without the font; a bullet keeps the list readable.
                builder.Append(FallbackBullet);
            } else {
                // Numbered markers keep their digits and punctuation, which
                // symbol fonts place at the ASCII codes.
                builder.Append(code < 0x80 ? (char)code : character);
            }
        }
        return (builder.ToString(), true);
    }

    private static bool IsUnmappedSymbolFont(string? fontFamily) =>
        string.Equals(fontFamily, "Wingdings 2", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(fontFamily, "Wingdings 3", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(fontFamily, "Marlett", StringComparison.OrdinalIgnoreCase);
}
