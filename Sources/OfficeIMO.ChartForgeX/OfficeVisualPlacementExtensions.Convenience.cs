using OfficeIMO.Core.Internal;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;

namespace OfficeIMO.ChartForgeX;

public static partial class OfficeVisualPlacementExtensions {
    /// <summary>Inserts a visual in Word, constraining its natural width to the paragraph's content area when no size is supplied.</summary>
    public static WordImage AddVisualArtifact(this WordParagraph paragraph, VisualArtifact artifact,
        OfficeVisualConversionOptions? options = null, WordImageTextWrapping wrapping = WordImageTextWrapping.InLineWithText) =>
        Place(artifact, options, conversion => {
            ArgumentNullException.ThrowIfNull(paragraph);
            if (options?.WidthPoints == null && options?.HeightPoints == null) {
                double width = paragraph.GetContentWidth().ToPoints();
                if (conversion.WidthPoints > width) conversion = conversion.WithSize(width);
            }
            return paragraph.AddVisualArtifact(conversion, wrapping);
        });

    /// <summary>Inserts a visual anchored to a worksheet cell.</summary>
    public static ExcelImage AddVisualArtifact(this ExcelSheet sheet, int row, int column, VisualArtifact artifact,
        OfficeVisualConversionOptions? options = null, OfficeLength offsetX = default, OfficeLength offsetY = default) =>
        Place(artifact, options, conversion => sheet.AddVisualArtifact(row, column, conversion, offsetX, offsetY));

    /// <summary>Inserts a visual at a slide position expressed in points.</summary>
    /// <remarks>Use a layout box to constrain both dimensions.</remarks>
    public static PowerPointImage AddVisualArtifact(this PowerPointSlide slide, VisualArtifact artifact,
        double leftPoints = 0D, double topPoints = 0D, OfficeVisualConversionOptions? options = null) =>
        Place(artifact, options, conversion => slide.AddVisualArtifact(conversion, leftPoints, topPoints));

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

    /// <summary>Converts the visual, places it and delivers its fidelity report through the options.</summary>
    private static T Place<T>(VisualArtifact artifact, OfficeVisualConversionOptions? options, Func<OfficeVisualConversionResult, T> place) {
        // The placed value can be the caller's document, which must stay open when the callback throws.
        T placed = default!;
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            OfficeVisualConversionResult conversion = artifact.ToOfficeVisual(options);
            report = conversion.Report;
            placed = place(conversion);
            return true;
        });
        return placed;
    }
}
