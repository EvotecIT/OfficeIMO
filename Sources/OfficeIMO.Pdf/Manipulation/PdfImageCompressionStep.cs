namespace OfficeIMO.Pdf;

/// <summary>One image resolution and JPEG quality. A target size searches the ordered list; the named levels are three of its entries.</summary>
internal sealed class PdfImageCompressionStep {
    private PdfImageCompressionStep(int index, int dpi, int jpegQuality) {
        Index = index;
        Dpi = dpi;
        JpegQuality = jpegQuality;
    }

    internal int Index { get; }
    internal int Dpi { get; }
    internal int JpegQuality { get; }

    /// <summary>Best to smallest. Ordinary text stays readable at the last entry, but small print would not survive a smaller one.</summary>
    internal static IReadOnlyList<PdfImageCompressionStep> All { get; } = Create(
        (300, 90), (220, 85), (200, 80), (175, 76), (150, 72), (138, 65), (124, 57), (110, 50), (98, 43), (86, 36), (75, 30));

    internal static PdfImageCompressionStep? ForQuality(PdfImageQuality quality) => quality switch {
        PdfImageQuality.Original => null,
        PdfImageQuality.High => All[1],
        PdfImageQuality.Medium => All[4],
        PdfImageQuality.Low => All[7],
        _ => throw new ArgumentOutOfRangeException(nameof(quality), quality, "Unsupported image quality.")
    };

    private static PdfImageCompressionStep[] Create(params (int Dpi, int Quality)[] steps) {
        var result = new PdfImageCompressionStep[steps.Length];
        for (int index = 0; index < steps.Length; index++) result[index] = new PdfImageCompressionStep(index, steps[index].Dpi, steps[index].Quality);
        return result;
    }
}
