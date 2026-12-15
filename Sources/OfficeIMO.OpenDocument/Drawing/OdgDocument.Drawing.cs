using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

public sealed partial class OdgDocument {
    /// <summary>Projects every Draw page in document order with page-qualified feature losses.</summary>
    /// <param name="lossPolicy"><see cref="OfficeLossPolicy.Fail"/> rejects approximated shapes too; to accept those, keep <see cref="OfficeLossPolicy.Report"/> and call <see cref="OdfConversionReport.RequireNoSkippedOrUnsupported"/>.</param>
    /// <param name="forPrint">Selects print-visible layers instead of screen-visible layers.</param>
    /// <param name="maxPages">Maximum source page count accepted before projecting any page.</param>
    /// <param name="dateTimeFields">One date/time field settings snapshot for every page, or null to keep the stored field text.</param>
    /// <param name="cancellationToken">Cooperative cancellation between pages and shapes.</param>
    public OdfConversionResult<IReadOnlyList<OfficeDrawing>> ToDrawings(
        OfficeLossPolicy lossPolicy = OfficeLossPolicy.Report, bool forPrint = false, int maxPages = 1000,
        OdfDateTimeFieldProjectionOptions? dateTimeFields = null, CancellationToken cancellationToken = default) =>
        ToDrawings(lossPolicy, forPrint, maxPages, cancellationToken, dateTimeFields, null, null);

    /// <summary>Projects pages using caller-supplied fonts and shaping for both layout decisions and the returned drawings.</summary>
    /// <remarks>The immutable profile owns a font snapshot. Later changes to a returned drawing's fonts or shaping can change its layout without updating this operation's loss report.</remarks>
    /// <param name="renderingProfile">Fonts and shaping used for layout decisions and the returned drawings.</param>
    /// <param name="lossPolicy"><see cref="OfficeLossPolicy.Fail"/> rejects approximated shapes too.</param>
    /// <param name="forPrint">Selects print-visible layers instead of screen-visible layers.</param>
    /// <param name="maxPages">Maximum source page count accepted before projecting any page.</param>
    /// <param name="dateTimeFields">One date/time field settings snapshot for every page, or null to keep the stored field text.</param>
    /// <param name="cancellationToken">Cooperative cancellation between pages and shapes.</param>
    public OdfConversionResult<IReadOnlyList<OfficeDrawing>> ToDrawings(OfficeRenderingProfile renderingProfile,
        OfficeLossPolicy lossPolicy = OfficeLossPolicy.Report, bool forPrint = false, int maxPages = 1000,
        OdfDateTimeFieldProjectionOptions? dateTimeFields = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(renderingProfile);
        return ToDrawings(lossPolicy, forPrint, maxPages, cancellationToken, dateTimeFields, renderingProfile, null);
    }

    // Format bridges can supply the authoritative metrics of their final renderer without exposing callbacks publicly.
    internal OdfConversionResult<IReadOnlyList<OfficeDrawing>> ToDrawings(OfficeLossPolicy lossPolicy,
        bool forPrint, int maxPages, CancellationToken cancellationToken, OdfDateTimeFieldProjectionOptions? dateTimeFields,
        OfficeRenderingProfile? renderingProfile, OfficeDrawingTextMetrics? layoutMetrics) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentOutOfRangeException.ThrowIfLessThan(maxPages, 1);
        if (!Enum.IsDefined(typeof(OfficeLossPolicy), lossPolicy))
            throw new ArgumentOutOfRangeException(nameof(lossPolicy));
        IReadOnlyList<OdgPage> pages = Pages;
        if (pages.Count == 0) throw new InvalidOperationException("Draw page projection requires at least one source page.");
        if (pages.Count > maxPages)
            throw new InvalidOperationException("The drawing exceeds the configured " + maxPages.ToString(CultureInfo.InvariantCulture) + "-page projection limit.");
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
            var projected = page.ToDrawing(OfficeLossPolicy.Report, forPrint, cancellationToken, index + 1, pages.Count, fieldProjection, renderingProfile, layoutMetrics);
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
