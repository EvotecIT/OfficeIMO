namespace OfficeIMO.Pdf;

/// <summary>Bounded inspection of low-level resources owned by an existing PDF.</summary>
#pragma warning disable RS0026 // Whole-document and selected-page font inventories keep the established overload pair.
public sealed class PdfDocumentResources {
    private readonly PdfDocument _document;

    internal PdfDocumentResources(PdfDocument document) => _document = document;

    /// <summary>Inspects unique fonts declared by all pages and nested Form XObjects.</summary>
    public PdfFontInventory Fonts(PdfFontInspectionOptions? inspectionOptions = null) =>
        Fonts(inspectionOptions, null);

    private PdfFontInventory Fonts(
        PdfFontInspectionOptions? inspectionOptions,
        PdfLoadOptions? loadOptions) =>
        PdfFontInspector.Inspect(_document.GetReadDocument(loadOptions ?? _document.ReadOptions), inspectionOptions);

    /// <summary>Inspects unique fonts declared by pages resolved by a document-relative selector.</summary>
    public PdfFontInventory Fonts(
        OfficePageSelector selector,
        PdfFontInspectionOptions? inspectionOptions = null) {
        Guard.NotNull(selector, nameof(selector));
        PdfReadDocument document = _document.GetReadDocument(_document.ReadOptions);
        if (document.Pages.Count == 0) throw new InvalidOperationException("PDF does not contain any readable pages.");
        return PdfFontInspector.Inspect(document, inspectionOptions, selector.ResolveSelection(document.Pages.Count));
    }

    /// <summary>Attempts to inspect fonts, returning preflight diagnostics when blocked or failed.</summary>
    internal PdfOperationResult<PdfFontInventory> FontsResult(
        PdfFontInspectionOptions? inspectionOptions = null,
        PdfLoadOptions? loadOptions = null) =>
        _document.TryOperation(
            "Inspect fonts",
            PdfPreflightCapability.ReadLogicalObjects,
            () => Fonts(inspectionOptions, loadOptions),
            loadOptions ?? _document.ReadOptions);

    /// <summary>Builds a safe, immutable, bounded projection of the active PDF object graph.</summary>
    public PdfRawDocumentView RawStructure(PdfRawStructureOptions? structureOptions = null) =>
        RawStructure(structureOptions, null);

    private PdfRawDocumentView RawStructure(
        PdfRawStructureOptions? structureOptions,
        PdfLoadOptions? loadOptions) =>
        _document.GetReadDocument(loadOptions ?? _document.ReadOptions).RawStructure(structureOptions);

    /// <summary>Attempts to build a bounded raw object view with preflight diagnostics.</summary>
    internal PdfOperationResult<PdfRawDocumentView> RawStructureResult(
        PdfRawStructureOptions? structureOptions = null,
        PdfLoadOptions? loadOptions = null) =>
        _document.TryOperation(
            "Read raw structure",
            PdfPreflightCapability.ReadLogicalObjects,
            () => RawStructure(structureOptions, loadOptions),
            loadOptions ?? _document.ReadOptions);
}
