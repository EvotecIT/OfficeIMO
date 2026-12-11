using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Canonical PDF page image-export entry points.</summary>
public static partial class PdfImageExportExtensions {
    /// <summary>Exports one loaded PDF page and observes cancellation throughout supported render stages.</summary>
    /// <remarks>The page is the selection, so <see cref="OfficeImageExportOptions.PageSelector"/> must stay null.</remarks>
    internal static OfficeImageExportResult ToImage(
        this PdfReadPage page,
        PdfImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        PdfImageExportEngine.Export(page, options ?? new PdfImageExportOptions(), cancellationToken);

    /// <summary>Exports the pages selected by the options from a loaded document.</summary>
    internal static IReadOnlyList<OfficeImageExportResult> ToImages(
        this PdfReadDocument document,
        PdfImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        PdfImageExportEngine.Export(
            document,
            options ?? new PdfImageExportOptions(),
            initialDiagnostics: null,
            cancellationToken: cancellationToken);

    /// <summary>
    /// Exports pages from a source-to-PDF conversion while preserving its conversion diagnostics.
    /// This is the shared paged-image bridge for Markdown, AsciiDoc, LaTeX, RTF, OneNote, and other PDF adapters.
    /// </summary>
    internal static IReadOnlyList<OfficeImageExportResult> ToImages(
        this PdfDocumentConversionResult conversion,
        PdfImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(conversion, nameof(conversion));
        return PdfImageExportEngine.Export(
            token => {
                token.ThrowIfCancellationRequested();
                PdfReadDocument document = PdfReadDocument.Open(
                    conversion.ToBytes(token),
                    options: null,
                    cancellationToken: token);
                token.ThrowIfCancellationRequested();
                return document;
            },
            options ?? new PdfImageExportOptions(),
            initialDiagnostics: null,
            () => PdfImageExportEngine.MapConversionDiagnostics(conversion),
            cancellationToken);
    }
}
