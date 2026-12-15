#pragma warning disable RS0026, RS0027 // Each operation pairs its selector form with the params page-number convenience form.
namespace OfficeIMO.Pdf;

public sealed partial class PdfDocumentPages {
    /// <summary>Creates a new PDF containing the selected pages in selector order; the source is unchanged.</summary>
    public PdfDocument Extract(OfficePageSelector selector, CancellationToken cancellationToken = default) =>
        Extract(ResolveSelector(selector, _document.ReadOptions, cancellationToken), _document.ReadOptions, cancellationToken);

    /// <summary>Creates one PDF per source page; the source is unchanged.</summary>
    public IReadOnlyList<PdfDocument> Split(CancellationToken cancellationToken = default) =>
        Split(_document.ReadOptions, cancellationToken);

    /// <summary>Creates PDFs containing consecutive groups of the requested page count.</summary>
    public IReadOnlyList<PdfDocument> Split(int pagesPerDocument, CancellationToken cancellationToken = default) =>
        Split(pagesPerDocument, _document.ReadOptions, cancellationToken);

    /// <summary>Creates one PDF for each selector, in the given order; each part keeps its selector's page order.</summary>
    public IReadOnlyList<PdfDocument> Split(IReadOnlyList<OfficePageSelector> selectors, CancellationToken cancellationToken = default) {
        Guard.NotNull(selectors, nameof(selectors));
        if (selectors.Count == 0) throw new ArgumentException("At least one page selector must be specified.", nameof(selectors));
        int pageCount = GetSelectionPageCount(_document.ReadOptions, cancellationToken);
        if (pageCount < 1) throw new InvalidOperationException("PDF does not contain any readable pages.");
        var selections = new PdfPageSelection[selectors.Count];
        for (int i = 0; i < selections.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            selections[i] = (selectors[i] ?? throw new ArgumentException("Page selectors cannot contain null.", nameof(selectors))).ResolveSelection(pageCount);
        }
        return Split(selections, _document.ReadOptions, cancellationToken);
    }

    /// <summary>Creates a new PDF with the selected pages deleted.</summary>
    public PdfDocument Delete(OfficePageSelector selector, CancellationToken cancellationToken = default) =>
        Delete(ResolveSelector(selector, _document.ReadOptions, cancellationToken), _document.ReadOptions, cancellationToken);

    /// <summary>
    /// Creates a new PDF with every page copied in selector order. The result holds the rewritten document and the object
    /// numbers needed to retain annotation or object selections.
    /// </summary>
    public PdfPageRewriteResult Reorder(OfficePageSelector selector, CancellationToken cancellationToken = default) =>
        Reorder(ResolveSelector(selector, _document.ReadOptions, cancellationToken), _document.ReadOptions, cancellationToken);

    /// <summary>Creates a new PDF with the selected pages duplicated immediately after each source page.</summary>
    public PdfDocument Duplicate(OfficePageSelector selector, CancellationToken cancellationToken = default) =>
        Duplicate(ResolveSelector(selector, _document.ReadOptions, cancellationToken), _document.ReadOptions, cancellationToken);

    /// <summary>Creates a new PDF with the selected pages moved before a one-based page number; use page count + 1 to move them to the end.</summary>
    public PdfDocument Move(int insertBeforePageNumber, OfficePageSelector selector, CancellationToken cancellationToken = default) =>
        Move(insertBeforePageNumber, ResolveSelector(selector, _document.ReadOptions, cancellationToken), _document.ReadOptions, cancellationToken);

    /// <summary>Creates a new PDF with the selected pages set to an absolute rotation.</summary>
    public PdfDocument Rotate(int rotationDegrees, OfficePageSelector selector, CancellationToken cancellationToken = default) =>
        Rotate(rotationDegrees, ResolveSelector(selector, _document.ReadOptions, cancellationToken), _document.ReadOptions, cancellationToken);

    /// <summary>
    /// Turns the selected pages by a multiple of 90 degrees relative to each page's effective rotation. Positive values turn
    /// clockwise; mixed inherited rotations are resolved independently in one mutation.
    /// </summary>
    public PdfDocument RotateBy(int rotationDegrees, OfficePageSelector selector, CancellationToken cancellationToken = default) =>
        ApplyAttributes(new[] { PdfPageAttributeEdit.RotateBy(rotationDegrees, selector ?? throw new ArgumentNullException(nameof(selector))) }, cancellationToken);

    /// <summary>Resolves an optional selector against this document; <see langword="null"/> selects every page.</summary>
    private PdfPageSelection? ResolveOptionalSelector(OfficePageSelector? selector, CancellationToken cancellationToken = default) =>
        selector is null ? null : ResolveSelector(selector, _document.ReadOptions, cancellationToken);

    /// <summary>Attempts to extract pages resolved from a document-relative selector.</summary>
    internal PdfOperationResult<PdfDocument> ExtractResult(OfficePageSelector selector, PdfLoadOptions? options = null) {
        Guard.NotNull(selector, nameof(selector));
        return TryPageExtractionOperation("Extract pages", effectiveOptions => Extract(ResolveSelector(selector, effectiveOptions), effectiveOptions), options);
    }

    /// <summary>Attempts to delete pages resolved from a document-relative selector.</summary>
    internal PdfOperationResult<PdfDocument> DeleteResult(OfficePageSelector selector, PdfLoadOptions? options = null) {
        Guard.NotNull(selector, nameof(selector));
        PdfLoadOptions? effectiveOptions = options ?? _document.ReadOptions;
        return _document.TryMutationOperation(
            "Delete pages",
            PdfPreflightCapability.ManipulatePages,
            PdfMutationOperation.OrganizePages,
            () => Delete(ResolveSelector(selector, effectiveOptions), effectiveOptions),
            options);
    }

    /// <summary>Attempts to reorder pages resolved from a document-relative selector.</summary>
    internal PdfOperationResult<PdfDocument> ReorderResult(OfficePageSelector selector, PdfLoadOptions? options = null) {
        Guard.NotNull(selector, nameof(selector));
        PdfLoadOptions? effectiveOptions = options ?? _document.ReadOptions;
        return _document.TryMutationOperation(
            "Reorder pages",
            PdfPreflightCapability.ManipulatePages,
            PdfMutationOperation.OrganizePages,
            () => Reorder(ResolveSelector(selector, effectiveOptions), effectiveOptions).ToDocument(),
            options);
    }

    /// <summary>Attempts to duplicate pages resolved from a document-relative selector.</summary>
    internal PdfOperationResult<PdfDocument> DuplicateResult(OfficePageSelector selector, PdfLoadOptions? options = null) {
        Guard.NotNull(selector, nameof(selector));
        PdfLoadOptions? effectiveOptions = options ?? _document.ReadOptions;
        return _document.TryMutationOperation(
            "Duplicate pages",
            PdfPreflightCapability.ManipulatePages,
            PdfMutationOperation.OrganizePages,
            () => Duplicate(ResolveSelector(selector, effectiveOptions), effectiveOptions),
            options);
    }

    /// <summary>Attempts to move pages resolved from a document-relative selector.</summary>
    internal PdfOperationResult<PdfDocument> MoveResult(int insertBeforePageNumber, OfficePageSelector selector, PdfLoadOptions? options = null) {
        Guard.NotNull(selector, nameof(selector));
        PdfLoadOptions? effectiveOptions = options ?? _document.ReadOptions;
        return _document.TryMutationOperation(
            "Move pages",
            PdfPreflightCapability.ManipulatePages,
            PdfMutationOperation.OrganizePages,
            () => Move(insertBeforePageNumber, ResolveSelector(selector, effectiveOptions), effectiveOptions),
            options);
    }

    /// <summary>Attempts to rotate pages resolved from a document-relative selector.</summary>
    internal PdfOperationResult<PdfDocument> RotateResult(int rotationDegrees, OfficePageSelector selector, PdfLoadOptions? options = null) {
        Guard.NotNull(selector, nameof(selector));
        PdfLoadOptions? effectiveOptions = options ?? _document.ReadOptions;
        return _document.TryMutationOperation(
            "Rotate pages",
            PdfPreflightCapability.ManipulatePages,
            PdfMutationOperation.RotatePages,
            () => Rotate(rotationDegrees, ResolveSelector(selector, effectiveOptions), effectiveOptions),
            options);
    }

    private PdfPageSelection ResolveSelector(OfficePageSelector selector, PdfLoadOptions? options, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        Guard.NotNull(selector, nameof(selector));
        int pageCount = GetSelectionPageCount(options, cancellationToken);
        if (pageCount < 1) {
            throw new InvalidOperationException("PDF does not contain any readable pages.");
        }

        return selector.ResolveSelection(pageCount);
    }

    // Selection resolution needs page geometry, not permission to extract logical content.
    private int GetSelectionPageCount(PdfLoadOptions? options, CancellationToken cancellationToken = default) =>
        (_document.GetOpenedReadDocumentFactory(options, cancellationToken)?.Invoke() ??
            PdfReadDocument.Open(_document.GetBytesForOperation(cancellationToken), options, cancellationToken)).Pages.Count;
}
