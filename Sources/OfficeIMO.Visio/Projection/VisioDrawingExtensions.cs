using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

/// <summary>Projects cached Visio page content into reusable point-sized Drawing scenes without editing its source.</summary>
public static class VisioDrawingExtensions {
    /// <summary>Projects every source page in document order, including blank and background pages.</summary>
    /// <remarks>
    /// Stencil masters must first be instantiated on a page. ShapeSheet recalculation is not performed.
    /// <see cref="OfficeOutputOptions.OnReport"/> receives one <see cref="VisioDrawingConversionReport"/> for all pages, also before a
    /// refused projection throws.
    /// </remarks>
    public static IReadOnlyList<OfficeDrawing> ToDrawings(this VisioDocument document, VisioDrawingOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        VisioDrawingOptions operation = VisioDrawingOptions.Snapshot(options);
        return OfficeReportDelivery.Run(operation.OnReport, (out OfficeConversionReport report) => {
            OfficeConversionResult<IReadOnlyList<OfficeDrawing>, VisioDrawingConversionReport> projected = ConvertToDrawings(document, operation, cancellationToken);
            report = projected.Report;
            return projected.Value;
        });
    }

    /// <summary>Projects one page at its physical dimensions in points.</summary>
    /// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives the page's <see cref="VisioDrawingConversionReport"/>.</remarks>
    public static OfficeDrawing ToDrawing(this VisioPage page, VisioDrawingOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(page);
        VisioDrawingOptions operation = VisioDrawingOptions.Snapshot(options);
        return OfficeReportDelivery.Run(operation.OnReport, (out OfficeConversionReport report) => {
            OfficeConversionResult<OfficeDrawing, VisioDrawingConversionReport> projected = ConvertToDrawing(page, operation, cancellationToken);
            report = projected.Report;
            return projected.Value;
        });
    }

    // Format bridges keep the typed report to attach it to their own result.
    internal static OfficeConversionResult<IReadOnlyList<OfficeDrawing>, VisioDrawingConversionReport> ConvertToDrawings(
        VisioDocument document, VisioDrawingOptions operation, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (document.Pages.Count == 0) throw new InvalidOperationException("The Visio document has no pages. Instantiate stencil masters on a page before rendering.");
        if (document.Pages.Count > operation.MaxPages) throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, "MaxPages", operation.MaxPages, message: "Visio page count exceeds MaxPages.");
        List<OfficeDrawing> drawings = VisioDrawingProjection.Run(operation, operation.SourceName ?? document.FilePath, cancellationToken, context => {
            context.UseDocumentPages(document);
            var pages = new List<OfficeDrawing>(document.Pages.Count);
            for (int index = 0; index < document.Pages.Count; index++) pages.Add(context.Project(document.Pages[index], index + 1));
            return pages;
        }, out VisioDrawingConversionReport report);
        if (operation.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return new OfficeConversionResult<IReadOnlyList<OfficeDrawing>, VisioDrawingConversionReport>(drawings.AsReadOnly(), report);
    }

    internal static OfficeConversionResult<OfficeDrawing, VisioDrawingConversionReport> ConvertToDrawing(
        VisioPage page, VisioDrawingOptions operation, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        OfficeDrawing drawing = VisioDrawingProjection.Run(operation, operation.SourceName ?? page.OwnerDocument?.FilePath, cancellationToken,
            context => context.Project(page, 1), out VisioDrawingConversionReport report);
        if (operation.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return new OfficeConversionResult<OfficeDrawing, VisioDrawingConversionReport>(drawing, report);
    }
}
