namespace OfficeIMO.Drawing;

/// <summary>
/// What default Latin shaping does with printable ASCII in one TrueType font, answered per character and per pair, so a
/// caller can shape a run from remembered answers when no pair depends on the rest of the run.
/// </summary>
internal sealed class OfficePlainLatinShaping {
    private readonly OfficeTrueTypeFont _font;
    private readonly OfficeOpenTypeSubstitution? _substitution;

    internal OfficePlainLatinShaping(OfficeTrueTypeFont font, OfficeOpenTypeSubstitution? substitution) {
        _font = font;
        _substitution = substitution;
    }

    /// <summary>Maps a character. <paramref name="kept"/> tells whether text with letters may end with its nominal glyph.</summary>
    internal bool TryGetGlyph(char character, out int glyphId, out bool kept) {
        kept = false;
        if (character is < ' ' or > '~' || !_font.TryGetGlyphMetrics(character, out glyphId, out _)) {
            glyphId = 0;
            return false;
        }
        kept = Keeps(glyphId, character, OfficeOpenTypeSubstitution.NoNextGlyph);
        return true;
    }

    /// <summary>
    /// Reads the kerning of a pair in font units, or returns false when it depends on other pairs. Without letters the
    /// default features leave text alone; <paramref name="kept"/> tells whether they also do in text that has letters.
    /// </summary>
    internal bool TryGetPair(char left, int leftGlyph, char right, int rightGlyph, out int advance, out bool kept) {
        kept = Keeps(leftGlyph, left, rightGlyph);
        return _font.TryGetIndependentPairAdvance(leftGlyph, rightGlyph, left, right, out advance);
    }

    private bool Keeps(int glyphId, int scalar, int next) => _substitution == null || _substitution.KeepsNominalLatinGlyph(glyphId, scalar, next);
}
