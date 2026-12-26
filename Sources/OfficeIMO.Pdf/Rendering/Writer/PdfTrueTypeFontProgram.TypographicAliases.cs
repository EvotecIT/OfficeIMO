namespace OfficeIMO.Pdf;

internal sealed partial class PdfTrueTypeFontProgram {
    // Characters that are drawn with another character's glyph when a font has no glyph of its own.
    // A non-breaking hyphen is a hyphen that doesn't break, and the fixed spaces are spaces that
    // don't break; Word draws them with the font's hyphen and space glyphs.
    private static readonly (int Scalar, int[] Substitutes)[] TypographicAliases = {
        (0x2010, new[] { 0x002D }),
        (0x2011, new[] { 0x2010, 0x002D }),
        (0x00A0, new[] { 0x0020 }),
        (0x202F, new[] { 0x00A0, 0x0020 }),
        (0x2007, new[] { 0x00A0, 0x0020 }),
    };

    /// <summary>Whether the font lists its glyphs by character code, as Symbol and Wingdings do, and not by Unicode character.</summary>
    internal bool UsesSymbolCodes { get; }

    // Such a font keeps code c at U+F000 plus c. Office documents store its text as either, so both find the glyph,
    // except that U+00A0 stays the space it is in every other font.
    private static Dictionary<int, int> AddSymbolCodes(Dictionary<int, int> cmap) {
        var result = new Dictionary<int, int>(cmap);
        for (int code = 0x20; code <= 0xFF; code++) {
            if (code != 0xA0 && !result.ContainsKey(code) && cmap.TryGetValue(0xF000 + code, out int glyphId)) result[code] = glyphId;
        }
        return result;
    }

    private static Dictionary<int, int> AddTypographicAliases(Dictionary<int, int> cmap, bool symbolCodes) {
        Dictionary<int, int>? aliased = null;
        foreach ((int scalar, int[] substitutes) in TypographicAliases) {
            // The hyphen's code is another symbol in these fonts: a mailbox in Wingdings.
            if (symbolCodes && scalar is (0x2010 or 0x2011)) continue;
            Dictionary<int, int> current = aliased ?? cmap;
            if (current.TryGetValue(scalar, out int existing) && existing > 0) continue;
            foreach (int substitute in substitutes) {
                if (!current.TryGetValue(substitute, out int glyphId) || glyphId <= 0) continue;
                aliased ??= new Dictionary<int, int>(cmap);
                aliased[scalar] = glyphId;
                break;
            }
        }
        return aliased ?? cmap;
    }
}
