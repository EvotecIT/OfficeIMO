#pragma warning disable RS0026, RS0027 // Existing optional-parameter overload families keep their shape.

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocumentPages {
    /// <summary>Reports the delete operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> DeleteResult(PdfPageSelection selection, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Delete pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages,
            () => Delete(selection, effective, cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports the delete operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> DeleteResult(OfficePageSelector selector, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Delete pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages,
            () => Delete(ResolveSelector(selector, effective, cancellationToken), effective, cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports the delete operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> DeleteResult(string pageRanges, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Delete pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages,
            () => Delete(PdfPageSelection.Parse(pageRanges), effective, cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports the reorder operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> ReorderResult(PdfPageSelection selection, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Reorder pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages,
            () => Reorder(selection, effective, cancellationToken).ToDocument(), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports the reorder operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> ReorderResult(OfficePageSelector selector, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Reorder pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages,
            () => Reorder(ResolveSelector(selector, effective, cancellationToken), effective, cancellationToken).ToDocument(), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports the reorder operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> ReorderResult(string pageRanges, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Reorder pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages,
            () => Reorder(PdfPageSelection.Parse(pageRanges), effective, cancellationToken).ToDocument(), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports the duplicate operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> DuplicateResult(PdfPageSelection selection, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Duplicate pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages,
            () => Duplicate(selection, effective, cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports the duplicate operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> DuplicateResult(OfficePageSelector selector, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Duplicate pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages,
            () => Duplicate(ResolveSelector(selector, effective, cancellationToken), effective, cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports the duplicate operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> DuplicateResult(string pageRanges, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Duplicate pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages,
            () => Duplicate(PdfPageSelection.Parse(pageRanges), effective, cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports the move operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> MoveResult(int insertBeforePageNumber, PdfPageSelection selection, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Move pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages,
            () => Move(insertBeforePageNumber, selection, effective, cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports the move operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> MoveResult(int insertBeforePageNumber, OfficePageSelector selector, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Move pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages,
            () => Move(insertBeforePageNumber, ResolveSelector(selector, effective, cancellationToken), effective, cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports the move operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> MoveResult(int insertBeforePageNumber, string pageRanges, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Move pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages,
            () => Move(insertBeforePageNumber, PdfPageSelection.Parse(pageRanges), effective, cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports the rotate operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> RotateResult(int rotationDegrees, PdfPageSelection selection, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Rotate pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.RotatePages,
            () => Rotate(rotationDegrees, selection, effective, cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports the rotate operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> RotateResult(int rotationDegrees, OfficePageSelector selector, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Rotate pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.RotatePages,
            () => Rotate(rotationDegrees, ResolveSelector(selector, effective, cancellationToken), effective, cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports the rotate operation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> RotateResult(int rotationDegrees, string pageRanges, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Rotate pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.RotatePages,
            () => Rotate(rotationDegrees, PdfPageSelection.Parse(pageRanges), effective, cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Applies ordered page-attribute edits atomically through one output revision or rewrite.</summary>
    public void ApplyAttributes(IReadOnlyList<PdfPageAttributeEdit> edits, CancellationToken cancellationToken = default) =>
        _document.Adopt(_document.ApplyMutation(input => PdfPageEditor.EditPageAttributes(input, edits, _document.ReadOptions, cancellationToken),
            cancellationToken: cancellationToken));

    /// <summary>Sets a page boundary box on the selected pages, or every page when <paramref name="selector"/> is null.</summary>
    public void SetPageBox(PdfPageBoundaryBox box, double left, double bottom, double right, double top, OfficePageSelector? selector = null, CancellationToken cancellationToken = default) =>
        _document.Adopt(_document.ApplyMutation(input => PdfPageEditor.SetPageBoxWithReadOptions(input, box, left, bottom, right, top, _document.ReadOptions, cancellationToken, PdfPageSelection.ToPageNumbers(ResolveOptionalSelector(selector, cancellationToken))),
            cancellationToken: cancellationToken));

    /// <summary>Resizes the selected pages, or every page when <paramref name="selector"/> is null, to a page size.</summary>
    public void Resize(OfficePageSize pageSize, OfficePageSelector? selector = null, CancellationToken cancellationToken = default) =>
        Resize(new PdfPageResizeOptions(pageSize), selector, cancellationToken);

    /// <summary>
    /// Non-destructively crops the selected pages, or every page when <paramref name="selector"/> is null, and translates
    /// the chosen source rectangle to a zero-based page origin. Content outside the rectangle stays in the content
    /// streams but is clipped from display.
    /// </summary>
    public void CropAndTranslate(double left, double bottom, double right, double top, OfficePageSelector? selector = null, CancellationToken cancellationToken = default) =>
        _document.Adopt(_document.ApplyMutation(input => PdfPageEditor.CropAndTranslatePages(input, left, bottom, right, top, _document.ReadOptions, cancellationToken, PdfPageSelection.ToPageNumbers(ResolveOptionalSelector(selector, cancellationToken))),
            cancellationToken: cancellationToken));

    /// <summary>Sets the media box of the selected pages, or every page when <paramref name="selector"/> is null.</summary>
    public void SetMediaBox(double left, double bottom, double right, double top, OfficePageSelector? selector = null, CancellationToken cancellationToken = default) =>
        SetPageBox(PdfPageBoundaryBox.MediaBox, left, bottom, right, top, selector, cancellationToken);

    /// <summary>Sets the crop box of the selected pages, or every page when <paramref name="selector"/> is null.</summary>
    public void SetCropBox(double left, double bottom, double right, double top, OfficePageSelector? selector = null, CancellationToken cancellationToken = default) =>
        SetPageBox(PdfPageBoundaryBox.CropBox, left, bottom, right, top, selector, cancellationToken);

    /// <summary>Sets the bleed box of the selected pages, or every page when <paramref name="selector"/> is null.</summary>
    public void SetBleedBox(double left, double bottom, double right, double top, OfficePageSelector? selector = null, CancellationToken cancellationToken = default) =>
        SetPageBox(PdfPageBoundaryBox.BleedBox, left, bottom, right, top, selector, cancellationToken);

    /// <summary>Sets the trim box of the selected pages, or every page when <paramref name="selector"/> is null.</summary>
    public void SetTrimBox(double left, double bottom, double right, double top, OfficePageSelector? selector = null, CancellationToken cancellationToken = default) =>
        SetPageBox(PdfPageBoundaryBox.TrimBox, left, bottom, right, top, selector, cancellationToken);

    /// <summary>Sets the art box of the selected pages, or every page when <paramref name="selector"/> is null.</summary>
    public void SetArtBox(double left, double bottom, double right, double top, OfficePageSelector? selector = null, CancellationToken cancellationToken = default) =>
        SetPageBox(PdfPageBoundaryBox.ArtBox, left, bottom, right, top, selector, cancellationToken);

    /// <summary>Reports a relative page rotation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> RotateByResult(int rotationDegrees, PdfPageSelection selection, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Turn pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.RotatePages,
            () => _document.ApplyMutation(input => PdfPageEditor.EditPageAttributes(input,
                new[] { PdfPageAttributeEdit.RotateBy(rotationDegrees, selection.ToPageSelector()) }, effective, cancellationToken),
                effective, cancellationToken: cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports a relative page rotation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> RotateByResult(int rotationDegrees, OfficePageSelector selector, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Turn pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.RotatePages,
            () => _document.ApplyMutation(input => PdfPageEditor.EditPageAttributes(input,
                new[] { PdfPageAttributeEdit.RotateBy(rotationDegrees, selector) }, effective, cancellationToken),
                effective, cancellationToken: cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports a relative page rotation while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> RotateByResult(int rotationDegrees, string selector, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Turn pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.RotatePages,
            () => _document.ApplyMutation(input => PdfPageEditor.EditPageAttributes(input,
                new[] { PdfPageAttributeEdit.RotateBy(rotationDegrees, OfficePageSelector.Parse(selector)) }, effective, cancellationToken),
                effective, cancellationToken: cancellationToken), effective, cancellationToken: cancellationToken);
    }

    /// <summary>Reports a page-box edit while propagating cancellation as an exception.</summary>
    internal PdfOperationResult<PdfDocument> SetPageBoxResult(PdfPageBoundaryBox box, double left, double bottom, double right, double top,
        PdfPageSelection selection, CancellationToken cancellationToken, PdfLoadOptions? options = null) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        return _document.TryMutationOperation("Set page box", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ModifyPageAttributes,
            () => _document.ApplyMutation(input => PdfPageEditor.SetPageBoxWithReadOptions(input, box, left, bottom, right, top, effective,
                cancellationToken, selection.ToPageNumbers(GetSelectionPageCount(effective, cancellationToken), nameof(selection))),
                effective, cancellationToken: cancellationToken), effective, cancellationToken: cancellationToken);
    }
}
