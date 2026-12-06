namespace OfficeIMO.Pdf;

/// <summary>
/// One line of canvas text-box text as the PDF compositor lays it out, before the box width is applied.
/// All lengths are in points.
/// </summary>
public sealed class PdfCanvasTextLineMeasurement {
    internal PdfCanvasTextLineMeasurement(double advance, double height, double baselineOffset, bool canEncode, double? paintWidth) {
        Advance = advance;
        Height = height;
        BaselineOffset = baselineOffset;
        CanEncode = canEncode;
        PaintWidth = paintWidth;
    }

    /// <summary>Total advance width of the composed line.</summary>
    public double Advance { get; }

    /// <summary>Height of the composed line box.</summary>
    public double Height { get; }

    /// <summary>Distance from the top of the line box to the baseline.</summary>
    public double BaselineOffset { get; }

    /// <summary>True when the selected fonts, including any fallback fonts, can write every character of the run.</summary>
    public bool CanEncode { get; }

    /// <summary>
    /// Horizontal extent of the painted glyphs, from the leftmost ink (or the line start) to the rightmost ink
    /// (or the end of the advance). Null when paint was not requested, the text cannot be encoded, or glyph outlines
    /// are unavailable.
    /// </summary>
    public double? PaintWidth { get; }
}
