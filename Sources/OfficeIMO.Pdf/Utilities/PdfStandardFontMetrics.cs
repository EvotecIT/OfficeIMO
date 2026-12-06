namespace OfficeIMO.Pdf;

/// <summary>
/// Measures text with the built-in metrics of the standard PDF fonts, as viewers lay out unembedded standard-font text.
/// Lengths are in points.
/// </summary>
public static class PdfStandardFontMetrics {
    /// <summary>Returns the advance width of the text.</summary>
    /// <param name="text">Text to measure.</param>
    /// <param name="font">Standard PDF font face.</param>
    /// <param name="fontSize">Font size in points.</param>
    public static double MeasureWidth(string text, PdfStandardFont font, double fontSize) {
        Validate(text, font, fontSize);
        return PdfWriter.GetStandardTextAdvance(text, font, fontSize);
    }

    /// <summary>
    /// Returns how far the first glyph's ink extends left of the text origin, or zero when it starts at or after the origin.
    /// </summary>
    /// <param name="text">Text whose first character is measured.</param>
    /// <param name="font">Standard PDF font face.</param>
    /// <param name="fontSize">Font size in points.</param>
    public static double GetLeftInkOverhang(string text, PdfStandardFont font, double fontSize) {
        Validate(text, font, fontSize);
        return PdfWriter.GetStandardTextLeftInset(text, font, fontSize);
    }

    /// <summary>
    /// Returns how far the painted glyphs rise above the font's ascender, or zero when they stay below it.
    /// Spaces, no-break spaces and tabs paint nothing and do not contribute.
    /// </summary>
    /// <param name="text">Text to measure.</param>
    /// <param name="font">Standard PDF font face.</param>
    /// <param name="fontSize">Font size in points.</param>
    public static double GetTopInkOverhang(string text, PdfStandardFont font, double fontSize) {
        Validate(text, font, fontSize);
        return PdfWriter.GetStandardTextTopInset(text, font, fontSize);
    }

    private static void Validate(string text, PdfStandardFont font, double fontSize) {
        Guard.NotNull(text, nameof(text));
        Guard.StandardFont(font, nameof(font), "PDF font must be one of the supported standard PDF fonts.");
        Guard.Positive(fontSize, nameof(fontSize));
    }
}
