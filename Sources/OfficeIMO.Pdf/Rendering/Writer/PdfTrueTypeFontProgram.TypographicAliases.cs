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

    private static Dictionary<int, int> AddTypographicAliases(Dictionary<int, int> cmap) {
        Dictionary<int, int>? aliased = null;
        foreach ((int scalar, int[] substitutes) in TypographicAliases) {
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
