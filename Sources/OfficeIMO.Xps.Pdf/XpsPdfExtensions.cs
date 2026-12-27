using OfficeIMO.Core.Internal;
using OfficeIMO.Pdf;

namespace OfficeIMO.Xps;

/// <summary>Thin PDF export over the native XPS reader and existing PDF drawing engine.</summary>
public static partial class XpsPdfExtensions {
    internal static PdfDocumentConversionResult ConvertToPdfWithEvidence(this XpsDocument document, XpsPdfExportOptions? options,
        CancellationToken cancellationToken) =>
        Convert(document, XpsPdfExportOptions.CreateEffective(options), cancellationToken);

    // Entry points pass the validated snapshot from XpsPdfExportOptions.CreateEffective.
    private static PdfDocumentConversionResult Convert(XpsDocument document, XpsPdfExportOptions options,
        CancellationToken cancellationToken) =>
        OfficeInvalidFile.Convert(OfficeLimitOwners.Xps, () => ConvertCore(document, options, cancellationToken));

    private static PdfDocumentConversionResult ConvertCore(XpsDocument document, XpsPdfExportOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        var report = new PdfConversionReport();
        PdfCreateOptions pdfOptions = options.CreatePdfSnapshot();
        pdfOptions.ReportDiagnosticsTo(report, "OfficeIMO.Xps.Pdf");
        return new PdfDocumentConversionResult(CreatePdf(document, options, pdfOptions, cancellationToken), report);
    }

    private static PdfDocument CreatePdf(XpsDocument document, XpsPdfExportOptions options, PdfCreateOptions pdfOptions, CancellationToken cancellationToken) {
        if (document.Pages.Count == 0) throw new InvalidOperationException("PDF export requires at least one page.");
        var navigation = new XpsPdfNavigation(document, cancellationToken);
        // CatalogMarkers maps authored structure when the source has it; a source without structure stays untagged,
        // and None keeps paint and markup-order text.
        var structure = pdfOptions.TaggedStructureMode == PdfTaggedStructureMode.CatalogMarkers ? new XpsPdfLogicalStructure(document, cancellationToken) : null;
        pdfOptions.TaggedStructureMode = structure?.HasNativeStructure == true ? PdfTaggedStructureMode.CatalogMarkers : PdfTaggedStructureMode.None;
        var pdf = PdfDocument.CreateForImportedLayout(pdfOptions);
        var images = new XpsImageCache();
        long projectedSvgCharacters = 0, projectedPathCommands = 0;
        pdf.Compose(builder => {
            for (int pageIndex = 0; pageIndex < document.Pages.Count; pageIndex++) {
                var page = document.Pages[pageIndex];
                cancellationToken.ThrowIfCancellationRequested();
                var projection = new XpsSvgConverter(page, cancellationToken, explicitPageLinks: true, nativeDrawing: true, images: images).Convert(false);
                if (projection.Svg.Length > options.MaxSvgCharacters - projectedSvgCharacters)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Xps, "MaxSvgCharacters", options.MaxSvgCharacters, message: "XPS PDF projection exceeds MaxSvgCharacters.");
                if (projection.PathCommands > options.MaxPathCommands - projectedPathCommands)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Xps, "MaxPathCommands", options.MaxPathCommands, message: "XPS PDF projection exceeds MaxPathCommands.");
                projectedSvgCharacters += projection.Svg.Length;
                projectedPathCommands += projection.PathCommands;
                var drawing = XpsPage.ImportDrawing(navigation.MapLinks(projection.Svg, pageIndex, cancellationToken), cancellationToken, structure?.HasNativeStructure == true);
                double width = page.Width.ToPoints(), height = page.Height.ToPoints();
                builder.Page(p => p.Size(global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height)).Margin(new OfficeInsets(OfficeIMO.OfficeLength.Points(0),OfficeIMO.OfficeLength.Points(0),OfficeIMO.OfficeLength.Points(0),OfficeIMO.OfficeLength.Points(0)))
                    .Canvas(c => {
                        navigation.AddDestinations(c, projection, pageIndex, width, height, cancellationToken);
                        if (drawing.Elements.Count > 0) {
                            if (structure?.HasNativeStructure == true) c.SourceStructuredDrawing(drawing, width, height, structure.Paint(pageIndex));
                            else c.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height));
                        }
                        if (structure?.HasNativeStructure == true) structure.AddText(c, projection.TextSpans, pageIndex);
                        else foreach (var span in projection.TextSpans) {
                            cancellationToken.ThrowIfCancellationRequested();
                            c.SearchableText(span.Text, XpsPdfLogicalStructure.Quad(span));
                        }
                    }));
            }
        });
        return pdf;
    }
}
