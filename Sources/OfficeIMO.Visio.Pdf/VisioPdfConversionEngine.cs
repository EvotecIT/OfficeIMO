using OfficeIMO;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Visio.Pdf;

internal static partial class VisioPdfConversionEngine {
    // Entry points pass the validated snapshot from VisioPdfExportOptions.CreateEffective.
    internal static PdfCore.PdfDocumentConversionResult Convert(
        VisioDocument document,
        VisioPdfExportOptions operation,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();

        if (operation.Mode == VisioPdfProjectionMode.DiagramPages) return ConvertDiagramPages(document, operation, cancellationToken);

        OfficeDocumentModel normalized = document.ToOfficeDocumentModel(
            operation.SourceName,
            operation.VisioOptions,
            cancellationToken);
        // The projection works on this call's PDF writer settings and fails on loss when LossPolicy is Fail.
        PdfCore.ReaderPdfExportOptions projection = operation.ProjectionOptions.Clone();
        projection.PdfOptions = operation.CreatePdfSnapshot();
        projection.PdfOptions.MaxGeneratedOutputBytes = null;
        projection.MaxOutputBytes = operation.MaxOutputBytes;
        projection.LossPolicy = operation.LossPolicy;
        return PdfCore.OfficeDocumentModelPdfExtensions.ToPdfDocumentResult(normalized, projection, cancellationToken);
    }
}
