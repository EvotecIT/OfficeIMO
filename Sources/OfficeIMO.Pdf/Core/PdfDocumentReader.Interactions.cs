namespace OfficeIMO.Pdf;

internal sealed partial class PdfDocumentReader {
    /// <summary>Builds text-selection and interactive hit regions for one page in visual top-left coordinates.</summary>
    public PdfPageInteractionMap Interactions(
        int pageNumber,
        PdfPageInteractionOptions? interactionOptions = null,
        PdfLoadOptions? readOptions = null) =>
        Interactions(pageNumber, interactionOptions, ResolveReadOptions(readOptions), CancellationToken.None);

    internal PdfPageInteractionMap Interactions(int pageNumber, PdfPageInteractionOptions interactionOptions, CancellationToken cancellationToken) =>
        Interactions(pageNumber, interactionOptions, ResolveReadOptions(null), cancellationToken);

    // Every page of an opened document shares its one parse.
    private PdfPageInteractionMap Interactions(int pageNumber, PdfPageInteractionOptions? interactionOptions, PdfLoadOptions readOptions,
        CancellationToken cancellationToken) {
        PdfReadSnapshot snapshot = _document.GetReadSnapshot(readOptions, cancellationToken);
        return PdfPageInteractionMap.Create(snapshot.Document, PdfDocumentSource.GetWholeArrayOrCopy(snapshot.Bytes), pageNumber, interactionOptions, cancellationToken);
    }

    /// <summary>Creates a shared-Drawing word, line, region, and reading-order diagnostic overlay.</summary>
    public OfficeIMO.Drawing.OfficeDrawing LayoutDebugOverlay(
        int pageNumber,
        PdfLayoutDebugOverlayOptions? overlayOptions = null,
        PdfTextLayoutOptions? layoutOptions = null,
        PdfLoadOptions? readOptions = null) {
        return PdfLayoutDebugOverlay.CreateDrawing(
            _document.GetBytesForOperation(),
            pageNumber,
            overlayOptions,
            layoutOptions,
            ResolveReadOptions(readOptions));
    }

    /// <summary>Rasterizes a diagnostic overlay through the PDF owner's pixel budget.</summary>
    internal byte[] LayoutDebugOverlayPng(int pageNumber, double scale,
        PdfLayoutDebugOverlayOptions? overlayOptions, PdfTextLayoutOptions? layoutOptions, PdfLoadOptions? readOptions) =>
        PdfLayoutDebugOverlay.ToPng(_document.GetBytesForOperation(), pageNumber, scale,
            overlayOptions, layoutOptions, ResolveReadOptions(readOptions));

    /// <summary>Exports the first-party logical model to JSON, Markdown, ALTO XML, hOCR, or PAGE XML.</summary>
    public string ExportStructured(
        PdfStructuredExportFormat format,
        PdfTextLayoutOptions? layoutOptions = null) =>
        ExportStructured(format, layoutOptions, readOptions: null);

    /// <summary>Exports the first-party logical model with explicit read limits or credentials.</summary>
    public string ExportStructured(
        PdfStructuredExportFormat format,
        PdfTextLayoutOptions? layoutOptions,
        PdfLoadOptions? readOptions) {
        return PdfStructuredExportEngine.Export(_document.GetBytesForOperation(), format, layoutOptions, ResolveReadOptions(readOptions));
    }
}
