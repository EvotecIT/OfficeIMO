namespace OfficeIMO.Drawing;

/// <summary>One glyph of a horizontal run in paint order. Distances use the units of the requested font size.</summary>
internal readonly struct OfficePlacedGlyph {
    /// <summary>Points read for one glyph when its shape only guides other paint.</summary>
    internal const int MaximumOutlinePoints = 20_000;

    internal OfficePlacedGlyph(int glyphId, double advance, double offsetX, double offsetY, string text, int textIndex, int clusterStart) {
        GlyphId = glyphId;
        Advance = advance;
        OffsetX = offsetX;
        OffsetY = offsetY;
        Text = text;
        TextIndex = textIndex;
        ClusterStart = clusterStart;
    }

    internal int GlyphId { get; }
    /// <summary>Pen movement after the glyph, with kerning and tracking.</summary>
    internal double Advance { get; }
    internal double OffsetX { get; }
    /// <summary>Upward displacement from the baseline.</summary>
    internal double OffsetY { get; }
    internal string Text { get; }
    internal int TextIndex { get; }
    internal int ClusterStart { get; }

    /// <summary>Gives characters that select no glyph of their own, such as joiners, to the glyph before them.</summary>
    internal static OfficePlacedGlyph[] FromScalars(string text, IReadOnlyList<int> glyphs, IReadOnlyList<int> textIndexes,
        Func<int, double> advance, Func<int, double> offsetX) {
        var placed = new OfficePlacedGlyph[glyphs.Count];
        for (int index = 0; index < placed.Length; index++) {
            int start = index == 0 ? 0 : textIndexes[index];
            int end = index + 1 < placed.Length ? textIndexes[index + 1] : text.Length;
            placed[index] = new OfficePlacedGlyph(glyphs[index], advance(index), offsetX(index), 0D,
                text.Substring(start, end - start), start, start);
        }
        return placed;
    }
}

/// <summary>A font program whose runs can be painted from an embedded font file instead of outlines.</summary>
internal interface IOfficeGlyphRunFontProgram {
    /// <summary>
    /// Places the glyphs that the outline methods would paint for the same text and shaping result.
    /// Returns false for vertical or leftward pens and for text without a glyph of its own.
    /// </summary>
    bool TryPlaceGlyphs(string text, OfficeTextShapingResult? result, double fontSize, CancellationToken cancellationToken,
        out OfficePlacedGlyph[] glyphs);

    /// <summary>Gets a glyph's outline with its origin at 0,0, y down. Returns false for a glyph without a plain outline.</summary>
    bool TryGetGlyphContours(int glyphId, double fontSize, CancellationToken cancellationToken, out List<List<OfficePoint>> contours);

    /// <summary>
    /// Returns a standalone static font file with this program's glyph ids and advances. The caller must not
    /// change the bytes. Returns false when the program has none.
    /// </summary>
    bool TryGetStaticFontData(out byte[] data, OfficeTrueTypeVariations.WorkBudget? work = null, CancellationToken cancellationToken = default);
}
