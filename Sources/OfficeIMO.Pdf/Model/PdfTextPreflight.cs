namespace OfficeIMO.Pdf;

/// <summary>Provides standalone text encoding and shaping preflight without creating a PDF document.</summary>
public static class PdfTextPreflight {
    /// <summary>Finds text that cannot be represented by the generated WinAnsi standard-font path.</summary>
    public static IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeWinAnsi(
        string text,
        string source = "",
        string location = "") =>
        PdfTextDiagnostics.AnalyzeWinAnsiText(text, source, location);

    /// <summary>Finds text not covered by a supplied TrueType or OpenType/CFF font.</summary>
    public static IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeEmbeddedFont(
        string text,
        byte[] fontData,
        string source = "",
        string? fontName = null) {
        Guard.NotNull(fontData, nameof(fontData));
        return PdfTextDiagnostics.AnalyzeEmbeddedFontText(
            text,
            (byte[])fontData.Clone(),
            source,
            fontName);
    }

    /// <summary>Finds right-to-left, complex-script shaping, mark-positioning, and line-breaking requirements.</summary>
    /// <param name="text">Text to analyze.</param>
    /// <param name="fontData">Optional TrueType or OpenType/CFF font whose coverage is reported with the findings.</param>
    /// <param name="source">Label included in the findings.</param>
    /// <param name="fontName">Name of the supplied font in the findings.</param>
    public static IReadOnlyList<PdfTextShapingDiagnostic> AnalyzeAdvancedLayout(
        string text,
        byte[]? fontData = null,
        string source = "",
        string? fontName = null) =>
        fontData == null
            ? PdfTextDiagnostics.AnalyzeAdvancedTextLayout(text, source)
            : PdfTextDiagnostics.AnalyzeAdvancedTextLayout(text, fontData, source, fontName);
}
