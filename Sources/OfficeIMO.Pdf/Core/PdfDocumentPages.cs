#pragma warning disable RS0026, RS0027 // Existing optional-parameter overload families keep their shape.

namespace OfficeIMO.Pdf;

/// <summary>
/// Page extraction and editing operations for a <see cref="PdfDocument"/>. Edits change the document in place.
/// Edit methods take one-based page numbers (page 1 is the first page) through <see cref="OfficePageSelector"/>,
/// while the indexer and enumerator read the zero-based page list.
/// </summary>
public sealed partial class PdfDocumentPages {
    private readonly PdfDocument _document;

    internal PdfDocumentPages(PdfDocument document) {
        _document = document;
    }

    /// <summary>Places selected source pages onto printable sheets as vector page content and returns their cell mapping.</summary>
    public PdfImpositionResult ImposeNUp(PdfNUpOptions options, OfficePageSelector? selector = null) =>
        PdfPageImposer.ImposeNUp(_document.GetBytesForOperation(), options, ResolveOptionalSelector(selector), _document.ReadOptions);

    /// <summary>Creates a two-up duplex booklet in front/back print order. Source pages become visual sheet content.</summary>
    public PdfImpositionResult ImposeBooklet(PdfBookletOptions options, OfficePageSelector? selector = null) =>
        PdfPageImposer.ImposeBooklet(_document.GetBytesForOperation(), options, ResolveOptionalSelector(selector), _document.ReadOptions);

    /// <summary>
    /// Returns outline/bookmark-derived page ranges in document order.
    /// </summary>
    public IReadOnlyList<PdfBookmarkPageRange> BookmarkPageRanges(params string[] bookmarkTitles) {
        return BookmarkPageRanges(_document.ReadOptions, default, bookmarkTitles);
    }

    /// <summary>Returns sections at a one-based outline level, retaining nested pages up to the next bookmark at the same or an outer level.</summary>
    public IReadOnlyList<PdfBookmarkPageRange> BookmarkPageRanges(int level, params string[] bookmarkTitles) =>
        BookmarkPageRanges(level, bookmarkTitles, CancellationToken.None);

    /// <summary>Returns outline-level sections with cancellation and optional exact title selection.</summary>
    public IReadOnlyList<PdfBookmarkPageRange> BookmarkPageRanges(int level, IReadOnlyList<string> bookmarkTitles, CancellationToken cancellationToken = default) {
        if (level < 1) throw new ArgumentOutOfRangeException(nameof(level), "Outline levels are one-based.");
        Guard.NotNull(bookmarkTitles, nameof(bookmarkTitles));
        return GetBookmarkPageRanges(_document.ReadOptions, level, cancellationToken, bookmarkTitles.ToArray());
    }

    private IReadOnlyList<PdfBookmarkPageRange> BookmarkPageRanges(PdfLoadOptions? options, CancellationToken cancellationToken, params string[] bookmarkTitles) =>
        GetBookmarkPageRanges(options, null, cancellationToken, bookmarkTitles);

    private IReadOnlyList<PdfBookmarkPageRange> GetBookmarkPageRanges(PdfLoadOptions? options, int? level, CancellationToken cancellationToken, params string[] bookmarkTitles) {
        PdfDocumentInfo info = _document.Inspect(options, cancellationToken);
        PdfBookmarkPageRange[] allRanges = BuildBookmarkPageRanges(info, cancellationToken, level);
        if (bookmarkTitles is null || bookmarkTitles.Length == 0) {
            return allRanges;
        }

        var selected = new List<PdfBookmarkPageRange>(bookmarkTitles.Length);
        for (int i = 0; i < bookmarkTitles.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            string title = bookmarkTitles[i];
            Guard.NotNullOrWhiteSpace(title, nameof(bookmarkTitles));
            PdfBookmarkPageRange? match = allRanges.FirstOrDefault(range => string.Equals(range.Title, title, StringComparison.Ordinal));
            if (match is null) {
                throw new ArgumentException("Bookmark title '" + title + "' was not found or does not resolve to a page.", nameof(bookmarkTitles));
            }

            selected.Add(match);
        }

        return selected.AsReadOnly();
    }

    /// <summary>
    /// Creates one PDF for each outline/bookmark-derived page range.
    /// </summary>
    public IReadOnlyList<PdfDocument> SplitByBookmarks(params string[] bookmarkTitles) =>
        SplitByBookmarks(_document.ReadOptions, default, bookmarkTitles);

    private PdfDocument[] SplitByBookmarks(PdfLoadOptions? options, CancellationToken cancellationToken, params string[] bookmarkTitles) {
        // Inspecting the outline also requires copy permission. Check the split
        // first so restricted sources receive the same decision as other splits.
        PdfMutationPlan plan = _document.PlanMutation(PdfMutationOperation.ExtractPages, null, options, cancellationToken: cancellationToken);
        if (!plan.CanExecute) throw new PdfMutationBlockedException(plan);
        IReadOnlyList<PdfBookmarkPageRange> ranges = BookmarkPageRanges(options, cancellationToken, bookmarkTitles);
        if (ranges.Count == 0) {
            throw new InvalidOperationException("PDF does not contain any readable bookmarks with page destinations.");
        }

        return Split(ranges.Select(range => range.PageRange), options, cancellationToken);
    }

    /// <summary>
    /// Attempts to create one PDF per page, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<IReadOnlyList<PdfDocument>> SplitResult(PdfLoadOptions? options = null) {
        return TryPageExtractionOperation<IReadOnlyList<PdfDocument>>("Split pages", effectiveOptions => Split(effectiveOptions), options);
    }

    /// <summary>
    /// Attempts to create PDFs containing consecutive groups of the requested page count.
    /// </summary>
    internal PdfOperationResult<IReadOnlyList<PdfDocument>> SplitResult(int pagesPerDocument, PdfLoadOptions? options = null) {
        return TryPageExtractionOperation<IReadOnlyList<PdfDocument>>("Split page groups", effectiveOptions => Split(pagesPerDocument, effectiveOptions), options);
    }

    /// <summary>
    /// Attempts to create one PDF for each supplied page selection.
    /// </summary>
    internal PdfOperationResult<IReadOnlyList<PdfDocument>> SplitResult(IReadOnlyList<PdfPageSelection> selections, PdfLoadOptions? options = null) {
        Guard.NotNull(selections, nameof(selections));
        if (selections.Count == 0) {
            return TryPageExtractionOperation<IReadOnlyList<PdfDocument>>(
                "Split page selections",
                _ => throw new ArgumentException("At least one page selection must be specified.", nameof(selections)),
                options);
        }

        return TryPageExtractionOperation<IReadOnlyList<PdfDocument>>("Split page selections", effectiveOptions => Split(selections.ToArray(), effectiveOptions), options);
    }

    /// <summary>
    /// Attempts to create one PDF for each supplied inclusive page range, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<IReadOnlyList<PdfDocument>> SplitResult(IEnumerable<PdfPageRange> pageRanges, PdfLoadOptions? options = null) {
        Guard.NotNull(pageRanges, nameof(pageRanges));
        return TryPageExtractionOperation<IReadOnlyList<PdfDocument>>("Split page ranges", effectiveOptions => Split(pageRanges, effectiveOptions), options);
    }

    /// <summary>
    /// Attempts to create one PDF for each parsed page range, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<IReadOnlyList<PdfDocument>> SplitResult(string pageRanges, PdfLoadOptions? options = null) {
        return TryPageExtractionOperation<IReadOnlyList<PdfDocument>>("Split page ranges", effectiveOptions => Split(PdfPageRange.ParseMany(pageRanges), effectiveOptions), options);
    }

    /// <summary>
    /// Attempts to create one PDF for each outline/bookmark-derived page range.
    /// </summary>
    internal PdfOperationResult<IReadOnlyList<PdfDocument>> SplitByBookmarksResult(IReadOnlyList<string>? bookmarkTitles = null, PdfLoadOptions? options = null) {
        return TryPageExtractionOperation<IReadOnlyList<PdfDocument>>(
            "Split bookmarks",
            effectiveOptions => SplitByBookmarks(effectiveOptions, default, bookmarkTitles is null ? Array.Empty<string>() : bookmarkTitles.ToArray()),
            options);
    }

    private PdfDocument Delete(PdfPageSelection selection, PdfLoadOptions? readOptions, CancellationToken cancellationToken = default) =>
        _document.ApplyMutation(input => PdfPageEditor.DeletePagesWithReadOptions(input, readOptions, cancellationToken, selection.ToPageNumbers(GetSelectionPageCount(readOptions, cancellationToken), nameof(selection))), readOptions, cancellationToken: cancellationToken);

    /// <summary>
    /// Attempts to create a new PDF with selected pages deleted, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> DeleteResult(PdfPageSelection selection, PdfLoadOptions? options = null) {
        Guard.NotNull(selection, nameof(selection));
        return _document.TryMutationOperation("Delete pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages, () => Delete(selection, options ?? _document.ReadOptions), options);
    }

    /// <summary>
    /// Attempts to create a new PDF with pages described by page ranges deleted, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> DeleteResult(string pageRanges, PdfLoadOptions? options = null) {
        return _document.TryMutationOperation("Delete pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages, () => Delete(PdfPageSelection.Parse(pageRanges), options ?? _document.ReadOptions), options);
    }

    private PdfPageRewriteResult Reorder(PdfPageSelection selection, PdfLoadOptions? readOptions, CancellationToken cancellationToken = default) =>
        Reorder(options => selection.ToPageNumbers(GetSelectionPageCount(options, cancellationToken), nameof(selection)), readOptions, cancellationToken);

    private PdfPageRewriteResult Reorder(Func<PdfLoadOptions?, int[]> resolvePageNumbers, PdfLoadOptions? readOptions, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] input = _document.GetBytesForOperation(cancellationToken);
        var result = PdfPageEditor.ReorderPagesWithMapping(input, readOptions, resolvePageNumbers(readOptions), cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocument rewritten = _document.WithBytes(input, result.Bytes, readOptions, nameof(Reorder), cancellationToken: cancellationToken);
        return new PdfPageRewriteResult(rewritten, result.Map);
    }

    /// <summary>
    /// Attempts to create a new PDF with every page copied in the selected one-based order, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> ReorderResult(PdfPageSelection selection, PdfLoadOptions? options = null) {
        Guard.NotNull(selection, nameof(selection));
        return _document.TryMutationOperation("Reorder pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages, () => Reorder(selection, options ?? _document.ReadOptions).ToDocument(), options);
    }

    /// <summary>
    /// Attempts to create a new PDF with pages copied in parsed page-range order, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> ReorderResult(string pageRanges, PdfLoadOptions? options = null) {
        return _document.TryMutationOperation("Reorder pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages, () => Reorder(PdfPageSelection.Parse(pageRanges), options ?? _document.ReadOptions).ToDocument(), options);
    }

    private PdfDocument Duplicate(PdfPageSelection selection, PdfLoadOptions? readOptions, CancellationToken cancellationToken = default) =>
        _document.ApplyMutation(input => PdfPageEditor.DuplicatePagesWithReadOptions(input, readOptions, cancellationToken, selection.ToPageNumbers(GetSelectionPageCount(readOptions, cancellationToken), nameof(selection))), readOptions, cancellationToken: cancellationToken);

    /// <summary>
    /// Attempts to create a new PDF with selected pages duplicated, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> DuplicateResult(PdfPageSelection selection, PdfLoadOptions? options = null) {
        Guard.NotNull(selection, nameof(selection));
        return _document.TryMutationOperation("Duplicate pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages, () => Duplicate(selection, options ?? _document.ReadOptions), options);
    }

    /// <summary>
    /// Attempts to create a new PDF with parsed page ranges duplicated, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> DuplicateResult(string pageRanges, PdfLoadOptions? options = null) {
        return _document.TryMutationOperation("Duplicate pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages, () => Duplicate(PdfPageSelection.Parse(pageRanges), options ?? _document.ReadOptions), options);
    }

    private PdfDocument Move(int insertBeforePageNumber, PdfPageSelection selection, PdfLoadOptions? readOptions, CancellationToken cancellationToken = default) =>
        _document.ApplyMutation(input => PdfPageEditor.MovePagesWithReadOptions(input, insertBeforePageNumber, readOptions, cancellationToken, selection.ToPageNumbers(GetSelectionPageCount(readOptions, cancellationToken), nameof(selection))), readOptions, cancellationToken: cancellationToken);

    /// <summary>
    /// Attempts to create a new PDF with selected pages moved before the supplied one-based page number, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> MoveResult(int insertBeforePageNumber, PdfPageSelection selection, PdfLoadOptions? options = null) {
        Guard.NotNull(selection, nameof(selection));
        return _document.TryMutationOperation("Move pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages, () => Move(insertBeforePageNumber, selection, options ?? _document.ReadOptions), options);
    }

    /// <summary>
    /// Attempts to create a new PDF with parsed page ranges moved before the supplied one-based page number, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> MoveResult(int insertBeforePageNumber, string pageRanges, PdfLoadOptions? options = null) {
        return _document.TryMutationOperation("Move pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.OrganizePages, () => Move(insertBeforePageNumber, PdfPageSelection.Parse(pageRanges), options ?? _document.ReadOptions), options);
    }

    private PdfDocument Rotate(int rotationDegrees, PdfPageSelection selection, PdfLoadOptions? readOptions, CancellationToken cancellationToken = default) =>
        _document.ApplyMutation(input => PdfPageEditor.RotatePagesWithReadOptions(input, rotationDegrees, readOptions, cancellationToken, selection.ToPageNumbers(GetSelectionPageCount(readOptions, cancellationToken), nameof(selection))), readOptions, cancellationToken: cancellationToken);

    /// <summary>
    /// Attempts to create a new PDF with selected pages rotated, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> RotateResult(int rotationDegrees, PdfPageSelection selection, PdfLoadOptions? options = null) {
        Guard.NotNull(selection, nameof(selection));
        return _document.TryMutationOperation("Rotate pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.RotatePages, () => Rotate(rotationDegrees, selection, options ?? _document.ReadOptions), options);
    }

    /// <summary>
    /// Attempts to create a new PDF with parsed page ranges rotated, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> RotateResult(int rotationDegrees, string pageRanges, PdfLoadOptions? options = null) {
        return _document.TryMutationOperation("Rotate pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.RotatePages, () => Rotate(rotationDegrees, PdfPageSelection.Parse(pageRanges), options ?? _document.ReadOptions), options);
    }

    /// <summary>Resizes selected pages, or every page when <paramref name="selector"/> is null, with explicit fit, fill, alignment, and scaling settings.</summary>
#pragma warning disable RS0027 // The page-size overloads keep their established shape beside the options form.
    public void Resize(PdfPageResizeOptions options, OfficePageSelector? selector = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(options, nameof(options));
        PdfPageSelection? selection = ResolveOptionalSelector(selector, cancellationToken);
        _document.Adopt(_document.ApplyMutation(input => PdfPageEditor.ResizePages(input, options, _document.ReadOptions, selection, cancellationToken), cancellationToken: cancellationToken));
    }

    /// <summary>Destructively crops selected pages, or every page when <paramref name="selector"/> is null, by replacing the retained visual rectangle with a validated opaque raster page.</summary>
    /// <returns>The plans, preservation evidence and page renders of the crop, which is already applied to this document.</returns>
    public PdfDestructiveCropResult DestructiveCrop(double left, double bottom, double right, double top, PdfDestructiveCropOptions? options = null, OfficePageSelector? selector = null, CancellationToken cancellationToken = default) {
        byte[] input = _document.GetBytesForOperation(cancellationToken);
        PdfDestructiveCropResult result = PdfPageEditor.DestructiveCropPages(input, left, bottom, right, top,
            PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken), _document.ReadOptions, PdfPageSelection.ToPageNumbers(ResolveOptionalSelector(selector, cancellationToken)));
        _document.AdoptBytes(input, result.PdfBytes, null, nameof(DestructiveCrop), cancellationToken);
        return result;
    }
#pragma warning restore RS0027

    private static PdfBookmarkPageRange[] BuildBookmarkPageRanges(PdfDocumentInfo info, CancellationToken cancellationToken, int? level = null) {
        var outlines = new List<PdfBookmarkItem>();
        FlattenOutlines(info.Bookmarks, outlines, cancellationToken);

        var anchors = new List<PdfBookmarkItem>();
        for (int i = 0; i < outlines.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if ((!level.HasValue || outlines[i].Level <= level.Value) && outlines[i].PageNumber.HasValue) {
                int pageNumber = outlines[i].PageNumber!.Value;
                if (pageNumber >= 1 && pageNumber <= info.PageCount) {
                    anchors.Add(outlines[i]);
                }
            }
        }

        if (anchors.Count == 0) {
            return Array.Empty<PdfBookmarkPageRange>();
        }

        anchors = anchors
            .OrderBy(anchor => anchor.PageNumber!.Value)
            .ToList();

        var ranges = new List<PdfBookmarkPageRange>(anchors.Count);
        for (int i = 0; i < anchors.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfBookmarkItem anchor = anchors[i];
            if (level.HasValue && anchor.Level != level.Value) continue;
            int firstPage = anchor.PageNumber!.Value;
            int lastPage = info.PageCount;
            for (int j = i + 1; j < anchors.Count; j++) {
                int nextPage = anchors[j].PageNumber!.Value;
                if (nextPage > firstPage) {
                    lastPage = nextPage - 1;
                    break;
                }
            }

            if (lastPage < firstPage) {
                lastPage = firstPage;
            }

            ranges.Add(new PdfBookmarkPageRange(anchor.Title, anchor.Level, PdfPageRange.From(firstPage, lastPage), anchor));
        }

        return ranges.ToArray();
    }

    private static void FlattenOutlines(IReadOnlyList<PdfBookmarkItem> source, List<PdfBookmarkItem> destination, CancellationToken cancellationToken) {
        for (int i = 0; i < source.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfBookmarkItem outline = source[i];
            destination.Add(outline);
            if (outline.Children.Count > 0) {
                FlattenOutlines(outline.Children, destination, cancellationToken);
            }
        }
    }

    private PdfOperationResult<T> TryPageExtractionOperation<T>(
        string operationName,
        Func<PdfLoadOptions?, T> operation,
        PdfLoadOptions? options, CancellationToken cancellationToken = default) where T : class {
        PdfLoadOptions? effectiveOptions = options ?? _document.ReadOptions;
        PdfMutationPlan plan = _document.PlanMutation(PdfMutationOperation.ExtractPages, fieldNames: null, options: effectiveOptions, executionPreference: PdfMutationExecutionPreference.Auto, cancellationToken: cancellationToken);
        if (!plan.CanExecute) {
            return PdfOperationResult<T>.MutationBlocked(operationName, PdfPreflightCapability.ManipulatePages, plan);
        }

        try {
            return PdfOperationResult<T>.MutationSuccess(
                operationName,
                PdfPreflightCapability.ManipulatePages,
                plan,
                operation(effectiveOptions));
        } catch (OperationCanceledException) {
            throw;
        } catch (Exception ex) {
            return PdfOperationResult<T>.MutationFailed(
                operationName,
                PdfPreflightCapability.ManipulatePages,
                plan,
                ex);
        }
    }
}
