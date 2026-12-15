using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.ChartForgeX;
using static OfficeIMO.ChartForgeX.OfficeVisualPlacement;

namespace OfficeIMO.Pdf.ChartForgeX;

/// <summary>Places converted ChartForgeX artifacts in PDF documents.</summary>
public static class PdfVisualPlacementExtensions {
    /// <summary>Adds a converted ChartForgeX artifact to PDF flow content through the OfficeDrawing composition path.</summary>
    public static PdfContentBuilder AddVisualArtifact(
        this PdfContentBuilder content,
        OfficeVisualConversionResult conversion,
        OfficeAlignment? align = null,
        double? spacingBefore = null,
        double? spacingAfter = null,
        PdfDrawingStyle? style = null,
        string? linkUri = null,
        string? linkContents = null) {
        ArgumentNullException.ThrowIfNull(content);
        ArgumentNullException.ThrowIfNull(conversion);
        PdfDrawingStyle effectiveStyle = ResolvePdfDrawingStyle(style, conversion.AlternativeText, conversion.IsDecorative);
        content.Item(item => item.Drawing(
            OfficeVisualPdfDrawingResolver.Resolve(conversion),
            align,
            ToLength(spacingBefore),
            ToLength(spacingAfter),
            effectiveStyle,
            linkUri,
            linkContents));
        return content;
    }

    /// <summary>Adds a converted ChartForgeX artifact to an existing PDF document.</summary>
    public static PdfDocument AddVisualArtifact(
        this PdfDocument document,
        OfficeVisualConversionResult conversion,
        OfficeAlignment? align = null,
        double? spacingBefore = null,
        double? spacingAfter = null,
        PdfDrawingStyle? style = null,
        string? linkUri = null,
        string? linkContents = null) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(conversion);
        PdfDrawingStyle effectiveStyle = ResolvePdfDrawingStyle(style, conversion.AlternativeText, conversion.IsDecorative);
        return document.Compose(compose => compose.Content(item => item.Drawing(
            OfficeVisualPdfDrawingResolver.Resolve(conversion),
            align,
            ToLength(spacingBefore),
            ToLength(spacingAfter),
            effectiveStyle,
            linkUri,
            linkContents)));
    }

    /// <summary>Adds a visual to PDF flow, with proportional width constrained to the actual content frame by default.</summary>
    public static PdfContentBuilder AddVisualArtifact(this PdfContentBuilder content, VisualArtifact artifact,
        OfficeVisualConversionOptions? options = null, OfficeAlignment? align = null, double? spacingBefore = null,
        double? spacingAfter = null, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) =>
        Place(artifact, options, conversion =>
            content.AddVisualArtifact(conversion, align, spacingBefore, spacingAfter, style, linkUri, linkContents));

    /// <summary>Adds a visual to an existing PDF document's flow.</summary>
    public static PdfDocument AddVisualArtifact(this PdfDocument document, VisualArtifact artifact,
        OfficeVisualConversionOptions? options = null, OfficeAlignment? align = null, double? spacingBefore = null,
        double? spacingAfter = null, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) =>
        Place(artifact, options, conversion =>
            document.AddVisualArtifact(conversion, align, spacingBefore, spacingAfter, style, linkUri, linkContents));

    private static OfficeLength? ToLength(double? points) => points is double value ? OfficeLength.Points(value) : null;

    private static PdfDrawingStyle ResolvePdfDrawingStyle(PdfDrawingStyle? style, string alternativeText, bool isDecorative) {
        PdfDrawingStyle effective = style?.Clone() ?? new PdfDrawingStyle { Decorative = isDecorative, ConstrainToContentWidth = true };
        if (isDecorative) {
            effective.Decorative = true;
            effective.AlternativeText = null;
        }
        if (!effective.Decorative && string.IsNullOrWhiteSpace(effective.AlternativeText)) {
            effective.AlternativeText = alternativeText;
        }

        return effective;
    }
}
