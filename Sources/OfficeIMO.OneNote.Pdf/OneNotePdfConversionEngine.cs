using OfficeIMO.Markdown.Pdf;
using OfficeIMO.OneNote.Markdown;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.OneNote.Pdf;

internal static class OneNotePdfConversionEngine {
    internal static PdfCore.PdfDocumentConversionResult Convert(OneNoteSection section, OneNotePdfExportOptions effective, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(section);
        if (effective.Mode == OneNotePdfProjectionMode.VisualPages)
            return OneNoteVisualPdfRenderer.Render(section.Name, OneNotePageTraversal.Flatten(section), effective, cancellationToken);
        // Tag fallback changes the projection settings between attempts, so the call works on its own copy.
        OneNotePdfExportOptions operation = effective.Clone();
        return ConvertWithTagFallback(projection => section.ConvertToMarkdownWithEvidence(projection), operation, cancellationToken);
    }

    internal static PdfCore.PdfDocumentConversionResult Convert(OneNoteNotebook notebook, OneNotePdfExportOptions effective, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(notebook);
        if (effective.Mode == OneNotePdfProjectionMode.VisualPages)
            return OneNoteVisualPdfRenderer.Render(notebook.Name, OneNotePageTraversal.Flatten(notebook), effective, cancellationToken);
        // Tag fallback changes the projection settings between attempts, so the call works on its own copy.
        OneNotePdfExportOptions operation = effective.Clone();
        return ConvertWithTagFallback(projection => notebook.ConvertToMarkdownWithEvidence(projection), operation, cancellationToken);
    }

    // Tags keep their symbols. When no available font covers a symbol, its tags are projected again as text markers
    // such as [Important], so the PDF does not fail on a missing glyph.
    private static PdfCore.PdfDocumentConversionResult ConvertWithTagFallback(
        Func<OneNoteMarkdownExportOptions, OneNoteMarkdownConversionResult> project,
        OneNotePdfExportOptions operation, System.Threading.CancellationToken cancellationToken) {
        var written = new HashSet<string>(StringComparer.Ordinal);
        operation.ProjectionOptions.WrittenTagSymbols = written;
        MarkdownPdfExportOptions retryOptions = operation.MarkdownOptions.Clone();
        PdfCore.PdfDocumentConversionResult result = ConvertProjection(project(operation.ProjectionOptions), operation.MarkdownOptions, cancellationToken);
        if (written.Count == 0) return result;

        // A symbol can be more than one character, such as an emoji with a variation selector.
        string[] missing = result.Value.AnalyzeTextEncodingForNextOutput(cancellationToken)
            .Select(static diagnostic => diagnostic.Text).Where(static text => text.Length > 0).Distinct(StringComparer.Ordinal).ToArray();
        var uncovered = new HashSet<string>(written.Where(symbol => missing.Any(text => symbol.Contains(text))), StringComparer.Ordinal);
        if (uncovered.Count == 0) return result;

        operation.ProjectionOptions.WrittenTagSymbols = null;
        operation.ProjectionOptions.TextMarkerTagSymbols = uncovered;
        return ConvertProjection(project(operation.ProjectionOptions), retryOptions, cancellationToken);
    }

    private static PdfCore.PdfDocumentConversionResult ConvertProjection(
        OneNoteMarkdownConversionResult projection,
        MarkdownPdfExportOptions pdfOptions, System.Threading.CancellationToken cancellationToken) {
        if (pdfOptions.PdfOptions.TextFallbacks != PdfCore.PdfTextFallbackFeatures.None) {
            pdfOptions.PdfOptions.TextFallbacks |= PdfCore.PdfTextFallbackFeatures.MultilingualFonts;
        }

        PdfCore.PdfDocumentConversionResult result = MarkdownPdfConverterExtensions.ConvertSnapshot(projection.Value, pdfOptions, cancellationToken);
        return result.WithSourceConversionReport(projection.Report);
    }
}
