using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Managed page rendering and drawing projection for a loaded PDF document.
/// </summary>
public sealed class PdfDocumentRenderer {
    private readonly PdfDocument _document;

    internal PdfDocumentRenderer(PdfDocument document) {
        _document = document;
    }

    /// <summary>
    /// Renders one page to pixels for a host that uses them in process, as <see cref="Pages"/> would render it with a raster
    /// format, without encoding them.
    /// </summary>
    internal (OfficeRasterImage Raster, PdfPageRenderResult Result) RenderRaster(int pageNumber, PdfImageExportOptions? options,
        CancellationToken cancellationToken) =>
        PdfImageExportEngine.RenderRaster(token => _document.GetReadDocument(_document.ReadOptions, token), pageNumber, options, cancellationToken);

    /// <summary>Projects a one-based PDF page into the shared editable drawing scene.</summary>
    public OfficeDrawing Drawing(int pageNumber) => _document.Reader.Drawing(pageNumber);

    /// <summary>Creates a drawing overlay that visualizes recovered page interactions and layout regions.</summary>
    public OfficeDrawing LayoutDebugOverlay(
        int pageNumber,
        PdfLayoutDebugOverlayOptions? options = null,
        PdfTextLayoutOptions? layoutOptions = null,
        PdfLoadOptions? loadOptions = null) =>
        _document.Reader.LayoutDebugOverlay(pageNumber, options, layoutOptions, loadOptions);

    /// <summary>Renders a transparent diagnostic overlay to PNG within the supplied element and raster-pixel budgets.</summary>
    public byte[] LayoutDebugOverlayPng(int pageNumber, double scale = 1D,
        PdfLayoutDebugOverlayOptions? options = null, PdfTextLayoutOptions? layoutOptions = null, PdfLoadOptions? loadOptions = null) =>
        _document.Reader.LayoutDebugOverlayPng(pageNumber, scale, options, layoutOptions, loadOptions);

    /// <summary>Returns managed-renderer capability diagnostics for a one-based page.</summary>
    /// <param name="pageNumber">One-based page number.</param>
    /// <param name="options">Supplies <see cref="PdfImageExportOptions.MaxDiagnosticsPerPage"/> and <see cref="PdfImageExportOptions.MaxDiagnosticCharactersPerPage"/>.</param>
    public IReadOnlyList<PdfRenderCapabilityDiagnostic> CapabilityDiagnostics(
        int pageNumber, PdfImageExportOptions? options = null) =>
        _document.Reader.RenderCapabilityDiagnostics(pageNumber, renderOptions: options);

    /// <summary>Builds text-selection and interactive hit regions for a one-based page.</summary>
    public PdfPageInteractionMap Interactions(
        int pageNumber,
        PdfPageInteractionOptions? options = null,
        PdfLoadOptions? loadOptions = null) =>
        _document.Reader.Interactions(pageNumber, options, loadOptions);

    /// <summary>
    /// Renders the pages selected by <see cref="OfficeImageExportOptions.PageSelector"/>, or every page, to one report per page.
    /// </summary>
    /// <remarks>
    /// Raster output without a caller codec, shaping provider or font programs exposes only pixels, so documents that
    /// restrict content copying still render. <see cref="PdfImageExportOptions.ForDisplay"/> and
    /// <see cref="PdfImageExportOptions.ForPrint"/> return the viewing and printing settings; printing checks the printing
    /// permission and paints only annotations marked for printing. With <see cref="PdfImageExportOptions.ContinueOnError"/>
    /// a page that cannot be rendered returns a failed report instead of throwing.
    /// </remarks>
    public IReadOnlyList<PdfPageRenderResult> Pages(
        PdfImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        PdfImageExportEngine.RenderPages(token => _document.GetReadDocument(_document.ReadOptions, token), options, cancellationToken);
}
