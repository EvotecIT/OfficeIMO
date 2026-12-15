using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

/// <summary>Projects Draw pages through the public entry points and keeps the report they deliver, for assertions on both.</summary>
internal static class OdgDrawingProjection {
    internal static OdfConversionResult<OfficeDrawing> ProjectDrawing(this OdgPage page,
        OfficeLossPolicy lossPolicy = OfficeLossPolicy.Report, bool forPrint = false,
        OdfDateTimeFieldProjectionOptions? dateTimeFields = null, CancellationToken cancellationToken = default) =>
        Project(page, null, lossPolicy, forPrint, cancellationToken, dateTimeFields);

    internal static OdfConversionResult<OfficeDrawing> ProjectDrawing(this OdgPage page, OfficeRenderingProfile renderingProfile,
        OfficeLossPolicy lossPolicy = OfficeLossPolicy.Report, bool forPrint = false,
        OdfDateTimeFieldProjectionOptions? dateTimeFields = null, CancellationToken cancellationToken = default) =>
        Project(page, renderingProfile, lossPolicy, forPrint, cancellationToken, dateTimeFields);

    internal static OdfConversionResult<IReadOnlyList<OfficeDrawing>> ProjectDrawings(this OdgDocument document,
        OfficeLossPolicy lossPolicy = OfficeLossPolicy.Report, bool forPrint = false, int maxPages = 1000,
        OdfDateTimeFieldProjectionOptions? dateTimeFields = null, CancellationToken cancellationToken = default) =>
        Project(document, null, lossPolicy, forPrint, maxPages, cancellationToken, dateTimeFields);

    internal static OdfConversionResult<IReadOnlyList<OfficeDrawing>> ProjectDrawings(this OdgDocument document,
        OfficeRenderingProfile renderingProfile, OfficeLossPolicy lossPolicy = OfficeLossPolicy.Report, bool forPrint = false,
        int maxPages = 1000, OdfDateTimeFieldProjectionOptions? dateTimeFields = null, CancellationToken cancellationToken = default) =>
        Project(document, renderingProfile, lossPolicy, forPrint, maxPages, cancellationToken, dateTimeFields);

    private static OdfConversionResult<OfficeDrawing> Project(OdgPage page, OfficeRenderingProfile? renderingProfile,
        OfficeLossPolicy lossPolicy, bool forPrint, CancellationToken cancellationToken, OdfDateTimeFieldProjectionOptions? dateTimeFields) {
        OdfConversionReport? report = null;
        OfficeDrawing drawing = page.ToDrawing(new OdgDrawingOptions {
            LossPolicy = lossPolicy, ForPrint = forPrint, DateTimeFields = dateTimeFields, RenderingProfile = renderingProfile,
            OnReport = finished => report = (OdfConversionReport)finished
        }, cancellationToken);
        return new OdfConversionResult<OfficeDrawing>(drawing, report!);
    }

    private static OdfConversionResult<IReadOnlyList<OfficeDrawing>> Project(OdgDocument document, OfficeRenderingProfile? renderingProfile,
        OfficeLossPolicy lossPolicy, bool forPrint, int maxPages, CancellationToken cancellationToken, OdfDateTimeFieldProjectionOptions? dateTimeFields) {
        OdfConversionReport? report = null;
        IReadOnlyList<OfficeDrawing> drawings = document.ToDrawings(new OdgDrawingOptions {
            LossPolicy = lossPolicy, ForPrint = forPrint, MaxPages = maxPages, DateTimeFields = dateTimeFields, RenderingProfile = renderingProfile,
            OnReport = finished => report = (OdfConversionReport)finished
        }, cancellationToken);
        return new OdfConversionResult<IReadOnlyList<OfficeDrawing>>(drawings, report!);
    }
}
