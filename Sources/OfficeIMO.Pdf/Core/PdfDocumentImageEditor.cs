namespace OfficeIMO.Pdf;

/// <summary>Finds and edits image placements on existing PDF pages.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfDocumentImageEditor {
    private readonly PdfDocument _document;

    internal PdfDocumentImageEditor(PdfDocument document) => _document = document;

    /// <summary>Extracts unique embedded image XObjects in page order, from every page or from the selected pages in selector order.</summary>
    /// <param name="pages">Optional document-relative page selector. Null extracts images from every page.</param>
    /// <param name="options">Optional read options. Null uses the document read options.</param>
    /// <param name="cancellationToken">Cancels the extraction before it starts.</param>
    public IReadOnlyList<PdfExtractedImage> Extract(OfficePageSelector? pages = null, PdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        return pages == null ? _document.Reader.Images(options) : _document.Reader.Images(pages, options);
    }

    /// <summary>Visits each embedded image without retaining all extracted payloads.</summary>
    public void Visit(Action<PdfExtractedImage> visit, CancellationToken cancellationToken = default) =>
        PdfImageExtractor.VisitImages(_document.GetReadDocument(_document.ReadOptions, cancellationToken), visit,
            cancellationToken);

    /// <summary>Attempts to extract images, returning preflight diagnostics when blocked or failed.</summary>
    internal PdfOperationResult<IReadOnlyList<PdfExtractedImage>> ExtractResult(PdfLoadOptions? readOptions = null) =>
        _document.Reader.ImagesResult(readOptions);

    /// <summary>Returns image placement invocations in page paint order, from every page or from the selected pages in selector order.</summary>
    /// <param name="pages">Optional document-relative page selector. Null returns placements from every page.</param>
    /// <param name="options">Optional read options. Null uses the document read options.</param>
    /// <param name="cancellationToken">Cancels the inspection.</param>
    public IReadOnlyList<PdfImagePlacement> GetPlacements(OfficePageSelector? pages = null, PdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        PdfLoadOptions effective = options ?? _document.ReadOptions;
        if (pages == null) return GetAllPlacements(effective, cancellationToken);
        int pageCount = _document.GetReadDocument(effective, cancellationToken).Pages.Count;
        if (pageCount == 0) throw new InvalidOperationException("PDF does not contain any readable pages.");
        return SelectPlacements(pages.ResolveSelection(pageCount), effective, cancellationToken);
    }

    private IReadOnlyList<PdfImagePlacement> GetAllPlacements(PdfLoadOptions options, CancellationToken cancellationToken) {
        byte[] bytes = _document.GetBytesForOperation(cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return PdfImageEditor.Placements(bytes, options);
    }

    /// <summary>Attempts to inspect image placements, returning preflight diagnostics when blocked or failed.</summary>
    internal PdfOperationResult<IReadOnlyList<PdfImagePlacement>> PlacementsResult(PdfLoadOptions? readOptions = null) =>
        _document.TryOperation(
            "Extract image placements",
            PdfPreflightCapability.ExtractImages,
            () => GetPlacements(options: readOptions),
            readOptions ?? _document.ReadOptions);

    /// <summary>Returns image placements whose page-space bounds intersect a region.</summary>
    /// <param name="region">Page region to intersect.</param>
    /// <param name="options">Optional read options. Null uses the document read options.</param>
    /// <param name="cancellationToken">Cancels the search.</param>
    public IReadOnlyList<PdfImagePlacement> Find(PdfPageRegion region, PdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        byte[] bytes = _document.GetBytesForOperation(cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return PdfImageEditor.Find(bytes, region, options ?? _document.ReadOptions);
    }

    /// <summary>Adds an image fitted to a page region.</summary>
    public PdfImageEditResult Add(PdfPageRegion target, byte[] imageBytes, PdfImageEditOptions? options = null, PdfLoadOptions? readOptions = null) =>
        Apply(input => PdfImageEditor.Add(input, target, imageBytes, options, readOptions ?? _document.ReadOptions), readOptions);

    /// <summary>Removes one exact image placement without removing text, paths, annotations, or other overlapping images.</summary>
    public PdfImageEditResult Remove(PdfImagePlacement placement, PdfLoadOptions? readOptions = null) =>
        Apply(input => PdfImageEditor.Remove(input, placement, readOptions ?? _document.ReadOptions), readOptions);

    /// <summary>
    /// Replaces one exact image placement while preserving portable position, size, and rotation. The selected
    /// <see cref="PdfImageEditOptions.Layer"/> controls its new relation to existing page content.
    /// </summary>
    public PdfImageEditResult Replace(PdfImagePlacement placement, byte[] imageBytes, PdfImageEditOptions? options = null, PdfLoadOptions? readOptions = null) =>
        Apply(input => PdfImageEditor.Replace(input, placement, imageBytes, options, readOptions ?? _document.ReadOptions), readOptions);

    /// <summary>
    /// Moves one exact image placement by a PDF user-space offset. The source payload, portable size, and rotation
    /// are preserved; the selected <see cref="PdfImageEditOptions.Layer"/> controls its new page-content layer.
    /// </summary>
    public PdfImageEditResult Move(PdfImagePlacement placement, double deltaX, double deltaY, PdfImageEditOptions? options = null, PdfLoadOptions? readOptions = null) =>
        Apply(input => PdfImageEditor.Move(input, placement, deltaX, deltaY, options, readOptions ?? _document.ReadOptions), readOptions);

    /// <summary>Scales an image proportionally around its center and translates that center in PDF user space.</summary>
    /// <remarks>Preserves the source payload and portable rotation. Clipped or non-portable placements are rejected by the same checks as movement.</remarks>
    public PdfImageEditResult Transform(PdfImagePlacement placement, double deltaX, double deltaY, double scale,
        PdfImageEditOptions? options = null, PdfLoadOptions? readOptions = null) =>
        Apply(input => PdfImageEditor.Transform(input, placement, deltaX, deltaY, scale, options, readOptions ?? _document.ReadOptions), readOptions);

    private PdfImageEditResult Apply(Func<byte[], PdfImageEditor.ImageMutationResult> operation, PdfLoadOptions? readOptions) {
        PdfImageEditor.ImageMutationResult? mutation = null;
        PdfDocument document = _document.ApplyMutation(input => {
            mutation = operation(input);
            return mutation.Bytes;
        }, readOptions, operationName: "Image");
        if (mutation is null) throw new InvalidOperationException("PDF image edit did not produce a mutation result.");
        _document.Adopt(document);
        return new PdfImageEditResult(_document, mutation.AffectedCount);
    }

    private System.Collections.ObjectModel.ReadOnlyCollection<PdfImagePlacement> SelectPlacements(
        PdfPageSelection selection,
        PdfLoadOptions? readOptions,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(selection, nameof(selection));
        PdfLoadOptions effective = readOptions ?? _document.ReadOptions;
        int pageCount = _document.GetReadDocument(effective, cancellationToken).Pages.Count;
        int[] selectedPages = selection.ToPageNumbers(pageCount, nameof(selection));
        IReadOnlyList<PdfImagePlacement> placements = GetAllPlacements(effective, cancellationToken);
        var selected = new List<PdfImagePlacement>();
        for (int pageIndex = 0; pageIndex < selectedPages.Length; pageIndex++) {
            int pageNumber = selectedPages[pageIndex];
            for (int placementIndex = 0; placementIndex < placements.Count; placementIndex++) {
                PdfImagePlacement placement = placements[placementIndex];
                if (placement.PageNumber == pageNumber) selected.Add(placement);
            }
        }
        return selected.AsReadOnly();
    }
}
