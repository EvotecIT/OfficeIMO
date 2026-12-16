using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.ChartForgeX;
using static OfficeIMO.ChartForgeX.OfficeVisualPlacement;

namespace OfficeIMO.Pdf.ChartForgeX;

/// <summary>Places converted ChartForgeX artifacts in PDF documents.</summary>
public static class PdfVisualPlacementExtensions {
    /// <summary>Adds a converted ChartForgeX artifact to PDF flow content through the OfficeDrawing composition path.</summary>
    public static PdfContentBuilder VisualArtifact(
        this PdfContentBuilder content,
        OfficeVisualConversionResult conversion,
        OfficeAlignment? alignment = null,
        OfficeLength? spacingBefore = null,
        OfficeLength? spacingAfter = null,
        PdfDrawingStyle? style = null,
        string? linkUri = null,
        string? linkContents = null) {
        ArgumentNullException.ThrowIfNull(content);
        ArgumentNullException.ThrowIfNull(conversion);
        PdfDrawingStyle effectiveStyle = ResolvePdfDrawingStyle(style, conversion.AltText, conversion.Decorative);
        OfficeIMO.Drawing.OfficeDrawing drawing = OfficeVisualPdfDrawingResolver.Resolve(conversion);
        content.Item(item => item.Drawing(drawing, alignment, spacingBefore, spacingAfter, effectiveStyle, linkUri, linkContents));
        return content;
    }

    /// <summary>Adds a converted ChartForgeX artifact to an existing PDF document.</summary>
    public static PdfDocument AddVisualArtifact(
        this PdfDocument document,
        OfficeVisualConversionResult conversion,
        OfficeAlignment? alignment = null,
        OfficeLength? spacingBefore = null,
        OfficeLength? spacingAfter = null,
        PdfDrawingStyle? style = null,
        string? linkUri = null,
        string? linkContents = null) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(conversion);
        PdfDrawingStyle effectiveStyle = ResolvePdfDrawingStyle(style, conversion.AltText, conversion.Decorative);
        OfficeIMO.Drawing.OfficeDrawing drawing = OfficeVisualPdfDrawingResolver.Resolve(conversion);
        return document.Compose(compose => compose.Content(item => item.Drawing(drawing, alignment, spacingBefore, spacingAfter,
            effectiveStyle, linkUri, linkContents)));
    }

    /// <summary>Adds a visual to PDF flow, with proportional width constrained to the actual content frame by default.</summary>
    public static PdfContentBuilder VisualArtifact(this PdfContentBuilder content, VisualArtifact artifact,
        OfficeAlignment? alignment = null, OfficeLength? spacingBefore = null, OfficeLength? spacingAfter = null,
        PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null,
        OfficeVisualConversionOptions? options = null) =>
        Place(artifact, options, conversion =>
            content.VisualArtifact(conversion, alignment, spacingBefore, spacingAfter, style, linkUri, linkContents));

    /// <summary>Adds a visual to an existing PDF document's flow.</summary>
    public static PdfDocument AddVisualArtifact(this PdfDocument document, VisualArtifact artifact,
        OfficeAlignment? alignment = null, OfficeLength? spacingBefore = null, OfficeLength? spacingAfter = null,
        PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null,
        OfficeVisualConversionOptions? options = null) =>
        Place(artifact, options, conversion =>
            document.AddVisualArtifact(conversion, alignment, spacingBefore, spacingAfter, style, linkUri, linkContents));

    private static PdfDrawingStyle ResolvePdfDrawingStyle(PdfDrawingStyle? style, string altText, bool decorative) {
        PdfDrawingStyle effective = style?.Clone() ?? new PdfDrawingStyle { Decorative = decorative, ConstrainToContentWidth = true };
        if (decorative) {
            effective.Decorative = true;
            effective.AltText = null;
        }
        if (!effective.Decorative && string.IsNullOrWhiteSpace(effective.AltText)) {
            effective.AltText = altText;
        }

        return effective;
    }
}
