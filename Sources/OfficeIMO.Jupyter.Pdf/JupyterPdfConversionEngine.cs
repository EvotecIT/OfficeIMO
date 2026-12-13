using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Jupyter.Markdown;
using OfficeIMO.Pdf;

namespace OfficeIMO.Jupyter.Pdf;

internal static class JupyterPdfConversionEngine {
    internal static PdfDocumentConversionResult Convert(
        JupyterDocument notebook, JupyterPdfExportOptions effective, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(notebook);
        cancellationToken.ThrowIfCancellationRequested();
        MarkdownPdfExportOptions pdfOptions = effective.MarkdownOptions.Clone();
        PdfResourcePolicy resourcePolicy = pdfOptions.PdfOptions.ResourcePolicy.Clone();
        resourcePolicy.AllowLocalFileAccess = false;
        resourcePolicy.AllowRemoteResourceResolution = false;
        pdfOptions.PdfOptions.ResourcePolicy = resourcePolicy;
        pdfOptions.BaseDirectory = null;
        pdfOptions.RemoteImageResolver = null;
        pdfOptions.MetadataFromFrontMatter = false;
        pdfOptions.ThemeFromFrontMatter = false;
        pdfOptions.PaginateFigures = true;
        if (pdfOptions.PdfOptions.TextFallbacks != PdfTextFallbackFeatures.None) {
            pdfOptions.PdfOptions.TextFallbacks |= PdfTextFallbackFeatures.MultilingualFonts;
        }

        OfficeConversionReport projectionReport = null!;
        JupyterMarkdownExportOptions projectionOptions = effective.CreateProjectionOptions();
        projectionOptions.OnReport = report => projectionReport = report;
        using MarkdownDocument projection = notebook.ToMarkdown(projectionOptions, cancellationToken);
        PdfDocumentConversionResult result = MarkdownPdfConverterExtensions.ConvertSnapshot(projection, pdfOptions, cancellationToken);
        return result.WithSourceConversionReport(projectionReport);
    }
}
