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

    /// <summary>Applies page-attribute edits atomically while observing cancellation.</summary>
    public PdfDocument ApplyAttributes(IReadOnlyList<PdfPageAttributeEdit> edits, CancellationToken cancellationToken = default) =>
        _document.ApplyMutation(input => PdfPageEditor.EditPageAttributes(input, edits, _document.ReadOptions, cancellationToken),
            cancellationToken: cancellationToken);

    /// <summary>Sets page boundary geometry with cooperative cancellation.</summary>
    public PdfDocument SetPageBox(PdfPageBoundaryBox box, double left, double bottom, double right, double top, OfficePageSelector? selector, CancellationToken cancellationToken = default) =>
        _document.ApplyMutation(input => PdfPageEditor.SetPageBoxWithReadOptions(input, box, left, bottom, right, top, _document.ReadOptions, cancellationToken, PdfPageSelection.ToPageNumbers(ResolveOptionalSelector(selector, cancellationToken))),
            cancellationToken: cancellationToken);

    /// <summary>Resizes selected pages with cooperative cancellation.</summary>
    public PdfDocument Resize(PdfPageSize pageSize, OfficePageSelector? selector, CancellationToken cancellationToken = default) =>
        Resize(new PdfPageResizeOptions(pageSize), selector, cancellationToken);

    /// <summary>Crops and translates selected pages while retaining the source read options and observing cancellation.</summary>
    public PdfDocument CropAndTranslate(double left, double bottom, double right, double top, OfficePageSelector? selector, CancellationToken cancellationToken = default) =>
        _document.ApplyMutation(input => PdfPageEditor.CropAndTranslatePages(input, left, bottom, right, top, _document.ReadOptions, cancellationToken, PdfPageSelection.ToPageNumbers(ResolveOptionalSelector(selector, cancellationToken))),
            cancellationToken: cancellationToken);

    /// <summary>Sets the media box while observing cancellation.</summary>
    public PdfDocument SetMediaBox(double left, double bottom, double right, double top, OfficePageSelector? selector, CancellationToken cancellationToken = default) =>
        SetPageBox(PdfPageBoundaryBox.MediaBox, left, bottom, right, top, selector, cancellationToken);

    /// <summary>Sets the crop box while observing cancellation.</summary>
    public PdfDocument SetCropBox(double left, double bottom, double right, double top, OfficePageSelector? selector, CancellationToken cancellationToken = default) =>
        SetPageBox(PdfPageBoundaryBox.CropBox, left, bottom, right, top, selector, cancellationToken);

    /// <summary>Sets the bleed box while observing cancellation.</summary>
    public PdfDocument SetBleedBox(double left, double bottom, double right, double top, OfficePageSelector? selector, CancellationToken cancellationToken = default) =>
        SetPageBox(PdfPageBoundaryBox.BleedBox, left, bottom, right, top, selector, cancellationToken);

    /// <summary>Sets the trim box while observing cancellation.</summary>
    public PdfDocument SetTrimBox(double left, double bottom, double right, double top, OfficePageSelector? selector, CancellationToken cancellationToken = default) =>
        SetPageBox(PdfPageBoundaryBox.TrimBox, left, bottom, right, top, selector, cancellationToken);

    /// <summary>Sets the art box while observing cancellation.</summary>
    public PdfDocument SetArtBox(double left, double bottom, double right, double top, OfficePageSelector? selector, CancellationToken cancellationToken = default) =>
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
