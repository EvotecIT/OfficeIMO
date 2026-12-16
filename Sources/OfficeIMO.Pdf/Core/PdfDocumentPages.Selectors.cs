#pragma warning disable RS0026 // Split overloads differ by the split rule; the cancellation token is optional on each.

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocumentPages {
    /// <summary>Creates a new PDF containing the selected pages in selector order; this document is unchanged.</summary>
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

    /// <summary>Removes the selected pages from this document.</summary>
    /// <param name="selector">One-based pages to remove.</param>
    /// <param name="cancellationToken">Cancels the edit before the document changes.</param>
    public void Remove(OfficePageSelector selector, CancellationToken cancellationToken = default) =>
        _document.Adopt(Delete(ResolveSelector(selector, _document.ReadOptions, cancellationToken), _document.ReadOptions, cancellationToken));

    /// <summary>
    /// Rewrites this document with every page copied in selector order and returns the object numbers needed to retain
    /// annotation or object selections.
    /// </summary>
    public PdfPageRewriteResult Reorder(OfficePageSelector selector, CancellationToken cancellationToken = default) {
        PdfPageRewriteResult result = Reorder(ResolveSelector(selector, _document.ReadOptions, cancellationToken), _document.ReadOptions, cancellationToken);
        _document.Adopt(result.ToDocument());
        return new PdfPageRewriteResult(_document, result.ObjectNumberMap);
    }

    /// <summary>Duplicates the selected pages, placing each copy immediately after its source page.</summary>
    public void Duplicate(OfficePageSelector selector, CancellationToken cancellationToken = default) =>
        _document.Adopt(Duplicate(ResolveSelector(selector, _document.ReadOptions, cancellationToken), _document.ReadOptions, cancellationToken));

    /// <summary>Moves the selected pages before a one-based page number; use page count + 1 to move them to the end.</summary>
    public void Move(int insertBeforePageNumber, OfficePageSelector selector, CancellationToken cancellationToken = default) =>
        _document.Adopt(Move(insertBeforePageNumber, ResolveSelector(selector, _document.ReadOptions, cancellationToken), _document.ReadOptions, cancellationToken));

    /// <summary>Sets the selected pages, or every page when <paramref name="selector"/> is null, to an absolute rotation.</summary>
    public void Rotate(int rotationDegrees, OfficePageSelector? selector = null, CancellationToken cancellationToken = default) {
        int[] pageNumbers = PdfPageSelection.ToPageNumbers(ResolveOptionalSelector(selector, cancellationToken));
        _document.Adopt(_document.ApplyMutation(input => PdfPageEditor.RotatePagesWithReadOptions(input, rotationDegrees, _document.ReadOptions, cancellationToken, pageNumbers),
            _document.ReadOptions, cancellationToken: cancellationToken));
    }

    /// <summary>
    /// Turns the selected pages, or every page when <paramref name="selector"/> is null, by a multiple of 90 degrees
    /// relative to each page's effective rotation. Positive values turn clockwise; mixed inherited rotations are
    /// resolved independently in one edit.
    /// </summary>
    public void RotateBy(int rotationDegrees, OfficePageSelector? selector = null, CancellationToken cancellationToken = default) =>
        ApplyAttributes(new[] { PdfPageAttributeEdit.RotateBy(rotationDegrees, selector) }, cancellationToken);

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
