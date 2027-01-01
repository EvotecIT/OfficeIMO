namespace OfficeIMO.Pdf;

internal sealed class PdfGeneratedDrawingAccessibilityEvidence {
    // A document has one record for each drawing, such as every cell border and background of its tables.
    private static readonly PdfGeneratedDrawingAccessibilityEvidence[] Values = {
        new(false, false), new(false, true), new(true, false), new(true, true)
    };

    internal static PdfGeneratedDrawingAccessibilityEvidence For(bool hasAlternativeText, bool isDecorativeArtifact) =>
        Values[(hasAlternativeText ? 2 : 0) + (isDecorativeArtifact ? 1 : 0)];

    private PdfGeneratedDrawingAccessibilityEvidence(bool hasAlternativeText, bool isDecorativeArtifact) {
        HasAlternativeText = hasAlternativeText;
        IsDecorativeArtifact = isDecorativeArtifact;
    }

    public bool HasAlternativeText { get; }

    public bool IsDecorativeArtifact { get; }
}
