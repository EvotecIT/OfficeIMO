using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.OpenDocument.Odg.Pdf;

internal static class OdgPdfConversionEngine {
    // Entry points pass the validated snapshot from OdgPdfExportOptions.CreateEffective. LossPolicy.Fail stops at the first
    // skipped or unsupported drawing feature with OdfConversionLossException; Report keeps projecting and reports the loss.
    internal static PdfDocumentConversionResult Convert(OdgDocument source, OdgPdfExportOptions operation, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(source);
        token.ThrowIfCancellationRequested();
        var pdfReport = new PdfConversionReport();
        PdfCreateOptions pdfOptions = operation.CreatePdfSnapshot();
        pdfOptions.ReportDiagnosticsTo(pdfReport, "OfficeIMO.OpenDocument.Odg.Pdf");
        var profile = new OfficeRenderingProfile("odg-pdf",
            textShapingProvider: pdfOptions.TextShapingProvider, textShapingLanguage: pdfOptions.Language);
        // Each drawing page becomes one PDF page, so the generated page limit (1,000 unless set) is checked before any page
        // is projected.
        OdfConversionResult<IReadOnlyList<OfficeDrawing>> projected = source.ToDrawings(
            operation.LossPolicy == OfficeLossPolicy.Fail ? OdfConversionLossPolicy.ThrowOnSkippedOrUnsupported : OdfConversionLossPolicy.ReportOnly,
            operation.ForPrint,
            pdfOptions.MaxGeneratedPages ?? OdgPdfExportOptions.DefaultMaxGeneratedPages, token, operation.DateTimeFields, profile, PdfWriter.CreateDrawingTextMetrics(pdfOptions, token));
        PdfDocument pdf = PdfDocument.CreateForImportedLayout(pdfOptions);
        foreach (OfficeDrawing drawing in projected.Value) {
            token.ThrowIfCancellationRequested();
            pdf.Compose(document => document.Page(builder => {
                builder.Size(global::OfficeIMO.OfficeLength.Points(drawing.Width), global::OfficeIMO.OfficeLength.Points(drawing.Height)).Margin(global::OfficeIMO.OfficeLength.Points(0));
                builder.Canvas(canvas => {
                    if (drawing.Elements.Count > 0) canvas.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(drawing.Width), global::OfficeIMO.OfficeLength.Points(drawing.Height));
                });
            }));
        }
        token.ThrowIfCancellationRequested();
        return new PdfDocumentConversionResult(pdf, pdfReport).WithSourceConversionReport(projected.Report);
    }
}
