using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

public sealed partial class OdgDocument {
    /// <summary>Projects every Draw page in document order with page-qualified feature losses.</summary>
    /// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives one <see cref="OdfConversionReport"/> for all pages; a refused
    /// call still reports the losses of every page. <see cref="OdgDrawingOptions.MaxPages"/> is checked before any page is projected.
    /// Cancellation is checked between pages and shapes.</remarks>
    public IReadOnlyList<OfficeDrawing> ToDrawings(OdgDrawingOptions? options = null, CancellationToken cancellationToken = default) {
        OdgDrawingOptions effective = OdgDrawingOptions.CreateEffective(options);
        return OfficeReportDelivery.Run(effective, (out OfficeConversionReport report) => {
            OdfConversionResult<IReadOnlyList<OfficeDrawing>> projected = ConvertToDrawings(OfficeLossPolicy.Report, effective.ForPrint,
                effective.MaxPages, cancellationToken, effective.DateTimeFields, effective.RenderingProfile, null);
            report = projected.Report;
            return projected.ApplyPolicy(effective.LossPolicy).Value;
        });
    }

    // Format bridges can supply the authoritative metrics of their final renderer without exposing callbacks publicly.
    internal OdfConversionResult<IReadOnlyList<OfficeDrawing>> ConvertToDrawings(OfficeLossPolicy lossPolicy,
        bool forPrint, int maxPages, CancellationToken cancellationToken, OdfDateTimeFieldProjectionOptions? dateTimeFields,
        OfficeRenderingProfile? renderingProfile, OfficeDrawingTextMetrics? layoutMetrics) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentOutOfRangeException.ThrowIfLessThan(maxPages, 1);
        if (!Enum.IsDefined(typeof(OfficeLossPolicy), lossPolicy))
            throw new ArgumentOutOfRangeException(nameof(lossPolicy));
        IReadOnlyList<OdgPage> pages = Pages;
        if (pages.Count == 0) throw new InvalidOperationException("Draw page projection requires at least one source page.");
        if (pages.Count > maxPages)
            throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, "MaxPages", maxPages, message: "The drawing exceeds the configured " + maxPages.ToString(CultureInfo.InvariantCulture) + "-page projection limit.");
        var fieldProjection = new OdfDateTimeFieldProjection(this, dateTimeFields);
        var report = new OdfConversionReport("ODG", "OfficeDrawing");
        if (GetXml("meta.xml").Root?.Element(OdfNamespaces.Office + "meta")?.Elements()
            .Any(element => element.Name != OdfNamespaces.Meta + "generator" && element.Name != OdfNamespaces.Meta + "document-statistic") == true)
            report.Add("document-metadata", OdfConversionMappingStatus.Skipped,
                message: "Source metadata is retained in ODF but is not copied into the drawing-page projection.");
        var drawings = new OfficeDrawing[pages.Count];
        for (int index = 0; index < pages.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            OdgPage page = pages[index];
            var projected = page.ConvertToDrawing(OfficeLossPolicy.Report, forPrint, cancellationToken, index + 1, pages.Count, fieldProjection, renderingProfile, layoutMetrics);
            string location = "page:" + (index + 1).ToString(CultureInfo.InvariantCulture) + ":" + page.Name;
            foreach (OdfConversionMapping mapping in projected.Report.Mappings)
                report.Add(location + "/" + mapping.Feature, mapping.Status, mapping.Count, mapping.Message);
            report.Add(location, OdfConversionMappingStatus.Converted, message: "The source page is projected at its original dimensions using " + (forPrint ? "print" : "screen") + " layer visibility.");
            drawings[index] = projected.Value;
        }
        // Checked once every page is projected, so a rejected call still reports the losses of all of them.
        report.ApplyPolicy(lossPolicy);
        cancellationToken.ThrowIfCancellationRequested();
        return new OdfConversionResult<IReadOnlyList<OfficeDrawing>>(Array.AsReadOnly(drawings), report);
    }
}
