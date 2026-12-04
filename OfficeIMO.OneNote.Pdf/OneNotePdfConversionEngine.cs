using OfficeIMO.Markdown.Pdf;
using OfficeIMO.OneNote.Markdown;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.OneNote.Pdf;

internal static class OneNotePdfConversionEngine {
    internal static PdfCore.PdfDocumentConversionResult Convert(OneNoteSection section, OneNotePdfExportOptions? options, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(section);
        OneNotePdfExportOptions operation = (options ?? new OneNotePdfExportOptions()).CloneForConversion();
        operation.ProjectionOptions.TextTagMarkers = true;
        OneNoteMarkdownConversionResult projection = section.ConvertToMarkdownWithEvidence(operation.ProjectionOptions);
        return ConvertProjection(projection, operation.MarkdownOptions, cancellationToken);
    }

    internal static PdfCore.PdfDocumentConversionResult Convert(OneNoteNotebook notebook, OneNotePdfExportOptions? options, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(notebook);
        OneNotePdfExportOptions operation = (options ?? new OneNotePdfExportOptions()).CloneForConversion();
        operation.ProjectionOptions.TextTagMarkers = true;
        OneNoteMarkdownConversionResult projection = notebook.ConvertToMarkdownWithEvidence(operation.ProjectionOptions);
        return ConvertProjection(projection, operation.MarkdownOptions, cancellationToken);
    }

    private static PdfCore.PdfDocumentConversionResult ConvertProjection(
        OneNoteMarkdownConversionResult projection,
        MarkdownPdfExportOptions pdfOptions, System.Threading.CancellationToken cancellationToken) {
        if (pdfOptions.TextFallbacks != PdfCore.PdfTextFallbackFeatures.None) {
            pdfOptions.TextFallbacks |= PdfCore.PdfTextFallbackFeatures.MultilingualFonts;
        }

        PdfCore.PdfDocumentConversionResult result = projection.Value.ConvertToPdfWithEvidence(pdfOptions, cancellationToken);
        return result.WithSourceConversionReport(projection.Report);
    }
}
