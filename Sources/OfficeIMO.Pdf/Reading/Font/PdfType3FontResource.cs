namespace OfficeIMO.Pdf;

internal sealed class PdfType3FontResource {
    private readonly IReadOnlyDictionary<int, string> _glyphNames;
    private readonly IReadOnlyDictionary<string, PdfStream> _glyphStreams;
    private readonly int _firstCharacter;
    private readonly IReadOnlyList<double> _widths;

    internal PdfType3FontResource(
        Matrix2D fontMatrix,
        PdfDictionary resources,
        bool isUncolored,
        IReadOnlyDictionary<int, string> glyphNames,
        IReadOnlyDictionary<string, PdfStream> glyphStreams,
        int firstCharacter,
        IReadOnlyList<double> widths,
        bool inheritsResources = false,
        (double X1, double Y1, double X2, double Y2) fontBox = default) {
        FontBox = fontBox;
        FontMatrix = fontMatrix;
        Resources = resources;
        IsUncolored = isUncolored;
        InheritsResources = inheritsResources;
        _glyphNames = glyphNames;
        _glyphStreams = glyphStreams;
        _firstCharacter = firstCharacter;
        _widths = widths;
    }

    internal Matrix2D FontMatrix { get; }

    internal PdfDictionary Resources { get; }

    /// <summary>The box around all glyphs in glyph space; empty when the font does not say.</summary>
    internal (double X1, double Y1, double X2, double Y2) FontBox { get; }

    internal bool IsUncolored { get; }

    /// <summary>The font declares no resources, so its glyphs use those of the page that shows them (ISO 32000-1, 9.6.5).</summary>
    internal bool InheritsResources { get; }

    internal PdfType3FontResource WithResources(PdfDictionary resources) =>
        new PdfType3FontResource(FontMatrix, resources, IsUncolored, _glyphNames, _glyphStreams, _firstCharacter, _widths, fontBox: FontBox);

    /// <summary>Estimates the local lookup dictionaries and widths without charging the shared PDF object graph.</summary>
    internal long EstimatedRetainedBytes =>
        (_glyphNames.Count + _glyphStreams.Count) * 96L + _widths.Count * (long)sizeof(double) + 256L;

    // A code without a glyph description paints nothing and still advances.
    private readonly PdfStream _emptyGlyph = new(new PdfDictionary(), Array.Empty<byte>());

    internal PdfStream GetGlyph(byte characterCode) =>
        _glyphNames.TryGetValue(characterCode, out string? glyphName) && _glyphStreams.TryGetValue(glyphName, out PdfStream? glyph) ||
        _glyphStreams.TryGetValue(".notdef", out glyph) ? glyph : _emptyGlyph;

    internal (double X, double Y) GetGlyphDisplacement(byte characterCode) {
        int index = characterCode - _firstCharacter;
        double width = index >= 0 && index < _widths.Count ? _widths[index] : 0D;
        return (FontMatrix.A * width, FontMatrix.B * width);
    }

    internal double SumNormalizedWidths(byte[]? characterCodes) {
        if (characterCodes == null) return 0D;
        double sum = 0D;
        for (int i = 0; i < characterCodes.Length; i++) {
            int index = characterCodes[i] - _firstCharacter;
            double width = index >= 0 && index < _widths.Count ? _widths[index] : 0D;
            (double x, double y) = GetGlyphDisplacement(characterCodes[i]);
            sum += Math.Sqrt((x * x) + (y * y)) * Math.Sign(width) * 1000D;
        }
        return sum;
    }
}
