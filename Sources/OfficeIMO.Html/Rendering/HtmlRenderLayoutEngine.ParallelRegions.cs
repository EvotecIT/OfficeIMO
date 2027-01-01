using AngleSharp.Dom;

namespace OfficeIMO.Html;

/// <summary>
/// Pages divide the items of flex and grid rows one by one: every item breaks where its own content allows it, repeats
/// its own table headers and footers and follows its own page breaks. A row ends where its longest item ends, and the
/// next row starts below. A region is one such container. It keeps its unbroken layout until a page ends inside it.
/// </summary>
internal sealed partial class HtmlRenderLayoutEngine {
    private readonly Dictionary<IElement, ParallelRegion> _parallelRegions = new();
    // The regions inside an element, for each element around them.
    private readonly Dictionary<IElement, List<IElement>> _parallelRegionsInside = new();
    private readonly Dictionary<IElement, ParallelRegionContext> _parallelRegionContexts = new();
    private readonly Dictionary<IElement, List<ProjectedParallelRegion>> _projectedParallelRegions = new();
    // Regions that keep their unbroken layout, and those that start on the page after the noted one.
    private readonly HashSet<IElement> _sourceParallelRegions = new();
    private readonly HashSet<IElement> _knownParallelRegions = new();
    private readonly Dictionary<IElement, int> _movedParallelRegions = new();
    private (HtmlRenderFlowBlock Block, List<(double Start, IElement Element)> Regions)? _placedParallelRegions;
    private bool? _hasTransforms;
    private IElement? _pagedRowItem;
    private IElement? _parallelRelayoutTarget;
    private IElement? _parallelRelayoutOwner;

    private void ResetParallelRegions() {
        _parallelRegions.Clear();
        _parallelRegionsInside.Clear();
        _parallelRegionContexts.Clear();
        _subgridRowTops.Clear();
        _subgridRowContentEnds.Clear();
        _subgridRowExtras.Clear();
        _projectedParallelRegions.Clear();
        _sourceParallelRegions.Clear();
        _knownParallelRegions.Clear();
        _movedParallelRegions.Clear();
        ResetColumnRows();
        _placedParallelRegions = null;
        _pageContinuation = null;
        _hasTransforms = null;
        _parallelRelayoutTarget = _parallelRelayoutOwner = _pagedRowItem = null;
    }

    /// <summary>Remembers a container whose items can be divided one by one. Returns whether they can.</summary>
    private bool RegisterParallelRegion(IElement element, HtmlRenderBoxStyle style, double contentY, double width,
        IReadOnlyList<ParallelRow> rows, IReadOnlyList<ParallelItem> items, IReadOnlyList<HtmlRenderAvoidBreakRange> keeps, bool dropsGapsAtPageTop) {
        if (!CanDivideParallelItems(element, style, rows, items)) {
            _parallelRegions.Remove(element);
            return false;
        }
        items = RegisterColumnRows(element, style, items) ?? items;
        if (!_parallelRegions.ContainsKey(element) && _knownParallelRegions.Add(element)) {
            for (IElement? parent = element; parent != null; parent = parent.ParentElement) {
                ChargeLayoutOperation("parallel region owners");
                if (!_parallelRegionsInside.TryGetValue(parent, out List<IElement>? inside)) _parallelRegionsInside.Add(parent, inside = new());
                inside.Add(element);
            }
        }
        _parallelRegions[element] = new ParallelRegion(contentY, width, rows, items, keeps, dropsGapsAtPageTop) {
            HasPageBreaks = items.Any(item => HasInteriorPageBreak(item.Block)) || PagedColumnsInside(element).Any(_columnPageBreakRegions.Contains)
        };
        return !_sourceParallelRegions.Contains(element);
    }

    private bool CanDivideParallelItems(IElement element, HtmlRenderBoxStyle style, IReadOnlyList<ParallelRow> rows, IReadOnlyList<ParallelItem> items) {
        if (_options.Mode != HtmlRenderMode.Paged || items.Count < 2 || style.WritingMode != "horizontal-tb") return false;
        // Items below each other are one flow already.
        var itemsInRow = new int[rows.Count];
        foreach (ParallelItem item in items) {
            for (int row = item.Row; row < item.EndRow; row++) itemsInRow[row]++;
        }
        if (itemsInRow.All(count => count < 2)) return false;
        foreach (ParallelItem item in items) {
            CheckCancellation();
            ChargeLayoutOperation("parallel item qualification");
            if (item.Style.WritingMode != "horizontal-tb" || item.Block.ForcedBreaks.Any(cut => cut.ChangesPageName)) return false;
        }
        bool hasPageBreaks = items.Any(item => HasInteriorPageBreak(item.Block));
        for (IElement? parent = element.ParentElement; parent != null; parent = parent.ParentElement) {
            // A break would move content out of a box that clips it at a fixed height.
            if (_layoutStyles.TryGetValue(parent, out HtmlRenderBoxStyle? ancestor) && (ancestor.WritingMode != "horizontal-tb"
                || hasPageBreaks && ancestor.OverflowY != "visible" && HasBoundedHeight(ancestor))) return false;
        }
        // Columns that were divided without the row pass the ends of their pages on as breaks of the whole row.
        return _projectedParallelRegions.ContainsKey(element) || _parallelRegionContexts.ContainsKey(element) || TakesPagesFromRow(element)
            || PagedColumnsInside(element).All(IsOpenColumnRegion);
    }

    private static bool HasBoundedHeight(HtmlRenderBoxStyle style) =>
        (style.ExplicitHeight.HasValue || style.MaxHeight.HasValue || style.AspectRatio.HasValue) && !style.AutoHeightLayoutStretch;

    /// <summary>A region that is already divided comes out the same each time the box around it is laid out again.</summary>
    private bool TryGetProjectedParallelRegion(IElement element, double containingWidth, HtmlRenderBoxStyle style, out HtmlRenderFlowBlock block) {
        block = null!;
        if (TryGetKeptColumnRows(element, containingWidth, style, out block)) return true;
        if (!_projectedParallelRegions.TryGetValue(element, out List<ProjectedParallelRegion>? layouts)
            || layouts.LastOrDefault(layout => layout.Width.Equals(containingWidth) && layout.Style.HasSameValues(style)) is not { } known) return false;
        CheckCancellation();
        ChargeLayoutOperation("divided parallel region");
        block = known.Block;
        return true;
    }

    private void KeepProjectedParallelRegion(IElement element, double containingWidth, HtmlRenderBoxStyle style, HtmlRenderFlowBlock block) {
        if (!_projectedParallelRegions.TryGetValue(element, out List<ProjectedParallelRegion>? layouts))
            _projectedParallelRegions.Add(element, layouts = new List<ProjectedParallelRegion>(2));
        // A region that is an item of another one is laid out at its own height and at the height of its row.
        if (layouts.Count == 4) layouts.RemoveAt(0);
        layouts.Add(new ProjectedParallelRegion(containingWidth, style.Clone(), block));
    }

    /// <summary>Whether page breaks inside items ask for a page although the block fits on this one.</summary>
    private bool HasOpenParallelPageBreaks(HtmlRenderFlowBlock block) => block.OwnerElement is { } owner
        && _parallelRegionsInside.TryGetValue(owner, out List<IElement>? regions)
        && regions.Any(region => IsOpenParallelRegion(region) && _parallelRegions[region].HasPageBreaks);

    /// <summary>
    /// Lays out a top-level block again when the end of a page lies in a region that no page has reached before, so that
    /// each item of the region is divided on its own.
    /// </summary>
    private bool TryRelayoutBlockForParallelRegion(HtmlRenderFlowBlock block, double offset, double available, double pageHeight, int pageNumber,
        HtmlCssPageGeometry geometry, out HtmlRenderFlowBlock reflowed) {
        reflowed = block;
        if (block.OwnerElement is not { } owner || available <= 0.0001D || !_parallelRegionsInside.ContainsKey(owner)) return false;
        if (!TryFindParallelRegion(PlaceParallelRegions(block, owner), block, offset, available, pageNumber,
            pageHeight, out IElement? target, out double contentStart)) return false;
        if (HasTooManyParallelLayouts(owner) || FindLayoutGeometry(block, pageNumber, geometry) is not { } layoutGeometry) return false;
        if (!IsLaidOutAlone(owner)) return false;
        var context = new ParallelRegionContext(offset + available - contentStart, pageNumber, geometry, block.PageName,
            CanMove: contentStart - LeadingEdges(target!) > offset + 0.0001D || available < pageHeight - 0.0001D);
        _parallelRelayoutOwner = owner;
        SetActivePageGeometry(layoutGeometry);
        HtmlRenderFlowBlock candidate = DivideParallelRegion(target!, context, () => LayoutPagedBlockAgain(block, owner, layoutGeometry, offset, available, pageHeight));
        SetActivePageGeometry(geometry);
        if (!_projectedParallelRegions.ContainsKey(target!)) return false;
        reflowed = candidate;
        return true;
    }

    /// <summary>Whether a block is the root or one of its children, which pages can lay out again.</summary>
    private bool IsLaidOutAlone(IElement owner) => IsAbsoluteDocumentRoot(owner) || PaginationLayoutRoot(owner) is var root
        && (ReferenceEquals(owner, root) || ReferenceEquals(owner.ParentElement, root));

    private IElement PaginationLayoutRoot(IElement owner) => IsAbsoluteDocumentRoot(owner) ? owner : _document.Body ?? _document.DocumentElement ?? owner;

    // The block that continues on a page of another width with new lines, and where these start.
    private (IElement? Owner, HtmlCssPageGeometry Geometry, HtmlInlineBreakProgress Progress, double Consumed)? _pageContinuation;

    /// <summary>Lays out a top-level block again for a page that starts at an offset in it.</summary>
    private HtmlRenderFlowBlock LayoutPagedBlockAgain(HtmlRenderFlowBlock block, IElement owner, HtmlCssPageGeometry geometry,
        double offset, double available, double pageHeight) {
        if (_pageContinuation is { } continuation && ReferenceEquals(continuation.Owner, owner)
            && TryRelayoutInlineContinuation(block, continuation.Geometry, continuation.Progress, continuation.Consumed, out HtmlRenderFlowBlock continued)) return continued;
        IElement root = PaginationLayoutRoot(owner);
        HtmlRenderBoxStyle rootStyle = ResolveRootStyle(root, geometry.ContentWidth);
        if (IsAbsoluteDocumentRoot(owner)) return LayoutAbsoluteDocumentRoot(owner, rootStyle, geometry.ContentWidth);
        double leading = ReferenceEquals(owner, root) ? 0D : block.LeadingFlowAdjustment;
        var boundary = new PagedFloatBoundary(offset + available + leading, pageHeight, offset + leading);
        return ReferenceEquals(owner, root) ? LayoutRootElement(root, geometry.ContentWidth, rootStyle, pageBoundary: boundary)
            : LayoutElement(owner, geometry.ContentWidth, ResolveTopLevelBlockStyle(owner, geometry.ContentWidth, rootStyle), rootStyle, 1, pageBoundary: boundary)
                .AdjustLeadingFlowSpace(leading);
    }

    /// <summary>Whether the first row of flex or grid items can start on the rest of the page, although the unbroken rows have no common place for a break.</summary>
    private bool StartsWithParallelRegion(HtmlRenderFlowBlock block, double available, double pageHeight, int pageNumber) =>
        block.OwnerElement is { } owner && _parallelRegionsInside.ContainsKey(owner) && IsLaidOutAlone(owner)
        && TryFindParallelRegion(PlaceParallelRegions(block, owner), block, 0D, available, pageNumber, pageHeight, out _, out _);

    /// <summary>The room above the first rows that start on the next page.</summary>
    private double RoomAboveMovedRegion(HtmlRenderFlowBlock block, double offset, double available, int pageNumber) {
        if (_placedParallelRegions is not { } placed || !ReferenceEquals(placed.Block, block)) return available;
        foreach ((double start, IElement element) in placed.Regions) {
            if (start >= offset + available + LeadingEdges(element) - 0.0001D) break;
            ChargeLayoutOperation("moved parallel regions");
            double top = start - LeadingEdges(element);
            if (top >= offset - 0.0001D && IsOpenParallelRegion(element) && _movedParallelRegions.TryGetValue(element, out int moved) && moved == pageNumber)
                return Math.Max(0D, Math.Min(available, top - offset));
        }
        return available;
    }

    /// <summary>The page whose width the block has. A block keeps it on later pages of another width.</summary>
    private HtmlCssPageGeometry? FindLayoutGeometry(HtmlRenderFlowBlock block, int pageNumber, HtmlCssPageGeometry geometry) {
        for (int number = pageNumber; ; number--) {
            if (!RequiresPageRelayout(block, geometry)) return geometry;
            if (number <= 1) return null;
            CheckCancellation();
            ChargeLayoutOperation("page of a parallel region");
            geometry = _pageRules.ResolveGeometry(number - 1, block.PageName, _options);
        }
    }

    private double LeadingEdges(IElement region) => _layoutStyles.TryGetValue(region, out HtmlRenderBoxStyle? style)
        ? style.MarginTop + style.BorderTopWidth + style.PaddingTop : 0D;

    /// <summary>Every layout of a long block for another region costs more, so they stop where the rest of the document needs the operation limit.</summary>
    private bool HasTooManyParallelLayouts(IElement owner) {
        if (!ReferenceEquals(_parallelRelayoutOwner, owner) || _operationBudget.LayoutOperations <= _options.MaxLayoutOperations * 3L / 4L) return false;
        _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.TableHeaderRepeatSuppressed,
            "Later flex and grid rows are divided at common places, because the block around them holds too many that cross pages.",
            OfficeDiagnosticSeverity.Warning, HtmlRenderStyleResolver.DescribeSource(owner), "parallel rows across pages");
        return true;
    }

    /// <summary>Lays out the box around a region with the pages known. A region that cannot be divided keeps its unbroken layout.</summary>
    private HtmlRenderFlowBlock DivideParallelRegion(IElement region, ParallelRegionContext context, Func<HtmlRenderFlowBlock> layout) {
        _parallelRegionContexts[region] = context;
        // The sizes that were measured before do not count the repeated table groups.
        ClearNestedMeasurements();
        IElement? outer = _parallelRelayoutTarget;
        _parallelRelayoutTarget = region;
        HtmlRenderFlowBlock block;
        try {
            block = layout();
        } finally {
            _parallelRelayoutTarget = outer;
        }
        if (_projectedParallelRegions.ContainsKey(region)) return block;
        _parallelRegionContexts.Remove(region);
        if (!_movedParallelRegions.TryGetValue(region, out int moved) || moved != context.PageNumber) _sourceParallelRegions.Add(region);
        ClearNestedMeasurements();
        return block;
    }

    /// <summary>The regions of a block in the order of their tops, found once for each layout of the block.</summary>
    private List<(double Start, IElement Element)> PlaceParallelRegions(HtmlRenderFlowBlock block, IElement owner) {
        if (_placedParallelRegions is { } known && ReferenceEquals(known.Block, block)) return known.Regions;
        var regions = new List<(double Start, IElement Element)>();
        double origin = IsAbsoluteDocumentRoot(owner) ? _absoluteRootPaddingOrigin
            : ReferenceEquals(owner, PaginationRoot(owner)) ? 0D : -block.LeadingFlowAdjustment;
        foreach (IElement region in _parallelRegionsInside[owner]) {
            CheckCancellation();
            if (!IsOpenParallelRegion(region)) continue;
            ChargeLayoutOperation("parallel region positions");
            if (!IsInsideDividedRegion(region, owner)
                && TryResolveParallelContentStart(region, owner, out double start)) regions.Add((ReferenceEquals(region, owner) && IsAbsoluteDocumentRoot(owner) ? start : start + origin, region));
        }
        // Outer regions come first where both start at the same place.
        regions = regions.OrderBy(region => region.Start).ThenBy(region => ElementDepth(region.Element)).ToList();
        _placedParallelRegions = (block, regions);
        return regions;
    }

    private bool IsOpenParallelRegion(IElement region) => _parallelRegions.ContainsKey(region)
        && !_parallelRegionContexts.ContainsKey(region) && !_sourceParallelRegions.Contains(region) && !_columnRows.ContainsKey(region);

    private bool IsInsideDividedRegion(IElement region, IElement owner) {
        for (IElement? parent = region.ParentElement; parent != null && !ReferenceEquals(region, owner); parent = parent.ParentElement) {
            if (_projectedParallelRegions.ContainsKey(parent)) return true;
            if (ReferenceEquals(parent, owner)) break;
        }
        return false;
    }

    private static int ElementDepth(IElement element) {
        int depth = 0;
        for (IElement? parent = element.ParentElement; parent != null; parent = parent.ParentElement) depth++;
        return depth;
    }

    /// <summary>The top of the content of a region below the top of the block of the element around it.</summary>
    private bool TryResolveParallelContentStart(IElement region, IElement owner, out double start) {
        start = 0D;
        if (ReferenceEquals(region, owner)) {
            start = LeadingEdges(region);
            return true;
        }
        if (!TryResolveColumnContentOrigin(region, owner, out PositionedPoint origin)) return false;
        start = origin.Y;
        return true;
    }

    /// <summary>Finds the first region that the rest of the page divides.</summary>
    private bool TryFindParallelRegion(List<(double Start, IElement Element)> regions, HtmlRenderFlowBlock block, double offset, double available,
        int pageNumber, double pageHeight, out IElement? target, out double contentStart) {
        target = null;
        contentStart = 0D;
        int low = 0, high = regions.Count;
        while (low < high) {
            int middle = low + ((high - low) >> 1);
            if (regions[middle].Start < offset - 0.0001D) low = middle + 1; else high = middle;
        }
        for (int index = low; index < regions.Count && regions[index].Start < offset + available - 0.0001D; index++) {
            CheckCancellation();
            ChargeLayoutOperation("parallel region discovery");
            (double start, IElement element) = regions[index];
            if (!IsOpenParallelRegion(element) || _movedParallelRegions.TryGetValue(element, out int moved) && moved == pageNumber) continue;
            ParallelRegion region = _parallelRegions[element];
            double remaining = offset + available - start;
            if (region.Extent <= remaining + 0.0001D && !region.HasPageBreaks) continue;
            // A page break before the region decides first where the region starts.
            if (TryGetNextForcedBreak(block.ForcedBreaks, offset, out HtmlRenderForcedBreak? cut) && cut!.Offset > offset + 0.0001D
                && cut.Offset <= start + 0.0001D) continue;
            if (start - LeadingEdges(element) > offset + 0.0001D && !CanStartParallelRow(region, 0, Enumerable.Range(0, region.Items.Count)
                    .Where(item => region.Items[item].Row == 0), region.Rows[0].Start, new ParallelPage(0, pageNumber, remaining - pageHeight, remaining, pageHeight, _activePageGeometry, null),
                    ResolveParallelRowBreaks(region)[1])) {
                // The page has no room for the first content, so the whole region goes to the next one.
                _movedParallelRegions[element] = pageNumber;
                continue;
            }
            if (!NeedsOwnItemBreaks(element, region, remaining, pageHeight)) {
                // All its items end at the same place, so the page can divide the whole region there.
                _sourceParallelRegions.Add(element);
                continue;
            }
            target = element;
            contentStart = start;
            return true;
        }
        return false;
    }

    /// <summary>Whether the page cannot divide all rows at one place that suits each item, or a table would lose its repeated groups.</summary>
    private bool NeedsOwnItemBreaks(IElement element, ParallelRegion region, double remaining, double pageHeight) {
        if (region.HasPageBreaks || region.Extent > remaining + pageHeight) return true;
        double? shared = null;
        double reached = double.NegativeInfinity;
        foreach (ParallelItem item in region.Items) {
            ChargeLayoutOperation("parallel item page ends");
            double start = region.Rows[item.Row].Start + item.Offset;
            if (start >= remaining - 0.0001D) continue;
            double bottom = start + LastAtomicParallelVisualBottom(item.Block.Visuals);
            if (bottom <= remaining + 0.0001D) {
                reached = Math.Max(reached, bottom);
                continue;
            }
            if (item.Block.ContinuationGroups.Count > 0 || item.Block.TrailingGroups.Count > 0) return true;
            double end = start + FindFragmentEnd(item.Block, 0D, remaining - start, fullPageHeight: pageHeight);
            if (shared.HasValue && Math.Abs(shared.Value - end) > 0.0001D) return true;
            shared = end;
        }
        if (shared.HasValue && reached > shared.Value + 0.0001D) return true;
        if (PagedColumnsInside(element).Any(columns => IsOpenColumnRegion(columns) && TryResolveParallelContentStart(columns, element, out double start)
            && start - region.ContentY < remaining
            && start - LeadingEdges(columns) - region.ContentY + _pagedColumnRegions[columns].PagedPaintExtent > remaining)) return true;
        return _parallelRegionsInside[element].Any(nested => !ReferenceEquals(nested, element) && IsOpenParallelRegion(nested)
            && TryResolveParallelContentStart(nested, element, out double start)
            && start - region.ContentY < remaining && start - region.ContentY + _parallelRegions[nested].Extent > remaining
            && NeedsOwnItemBreaks(nested, _parallelRegions[nested], remaining - start + region.ContentY, pageHeight));
    }

    /// <summary>Pages with the same width and viewport do not change the lines of their content.</summary>
    private bool SameParallelPages(HtmlCssPageGeometry left, HtmlCssPageGeometry right) => SamePageGeometry(left, right)
        || Math.Abs(left.ContentWidth - right.ContentWidth) <= 0.0001D && Math.Abs(left.Width - right.Width) <= 0.0001D
            && Math.Abs(left.Height - right.Height) <= 0.0001D
            && (!UsesPageAreaViewport || Math.Abs(PageAreaViewportHeight(left) - PageAreaViewportHeight(right)) <= 0.0001D);

    /// <summary>A row of a region: a flex line or a grid track. A fixed row does not grow with its content.</summary>
    private readonly record struct ParallelRow(double Start, double Size, bool IsFixed);

    private sealed class ParallelItem {
        private readonly FlexItem _source;
        private readonly Func<PagedFloatBoundary?, HtmlRenderFlowBlock> _layout;

        internal ParallelItem(FlexItem source, HtmlRenderFlowBlock block, HtmlRenderFlowBlock paged, int row, int endRow, double offset, Func<PagedFloatBoundary?, HtmlRenderFlowBlock> layout) {
            _source = source;
            Row = row;
            EndRow = endRow;
            Offset = offset;
            _layout = layout;
            Block = paged;
            Height = block.Height;
            Style = source.Style;
        }

        private ParallelItem(ParallelItem item, Func<HtmlRenderFlowBlock, HtmlRenderFlowBlock> change)
            : this(item._source, item.Block, change(item.Block), item.Row, item.EndRow, item.Offset, boundary => change(item._layout(boundary))) => Height = item.Height;

        internal ParallelItem WithBlocks(Func<HtmlRenderFlowBlock, HtmlRenderFlowBlock> change) => new(this, change);

        internal IElement? Element => _source.Element;
        internal int Row { get; }
        internal int EndRow { get; }
        /// <summary>The distance below the top of the row.</summary>
        internal double Offset { get; }
        internal HtmlRenderBoxStyle Style { get; }
        /// <summary>The unbroken item, with the content that overflows it.</summary>
        internal HtmlRenderFlowBlock Block { get; }
        internal double Height { get; }

        internal HtmlRenderFlowBlock Layout(HtmlRenderBoxStyle style, PagedFloatBoundary? boundary) {
            HtmlRenderBoxStyle current = _source.Style;
            _source.Style = style;
            try {
                return _layout(boundary);
            } finally {
                _source.Style = current;
            }
        }
    }

    private sealed class ParallelRegion {
        internal ParallelRegion(double contentY, double width, IReadOnlyList<ParallelRow> rows, IReadOnlyList<ParallelItem> items,
            IReadOnlyList<HtmlRenderAvoidBreakRange> keeps, bool dropsGapsAtPageTop) {
            ContentY = contentY;
            Width = width;
            Rows = rows;
            Items = items;
            Keeps = keeps;
            DropsGapsAtPageTop = dropsGapsAtPageTop;
            Extent = items.Max(item => rows[item.Row].Start + item.Offset + item.Block.Height);
        }
        internal double ContentY { get; }
        internal double Width { get; }
        internal IReadOnlyList<ParallelRow> Rows { get; }
        internal IReadOnlyList<ParallelItem> Items { get; }
        internal IReadOnlyList<HtmlRenderAvoidBreakRange> Keeps { get; }
        internal bool DropsGapsAtPageTop { get; }
        internal bool HasPageBreaks { get; init; }
        /// <summary>The height of the unbroken items from the top of the content.</summary>
        internal double Extent { get; }
    }

    /// <summary>The page on which the content of a region starts, and the room for it there.</summary>
    private sealed record ParallelRegionContext(double Remaining, int PageNumber, HtmlCssPageGeometry Geometry, string? PageName, bool CanMove) {
        /// <summary>The names of the following pages, for a box beside the flow. Its width does not follow the pages.</summary>
        internal Func<int, string?>? PageNames { get; init; }

        /// <summary>The heights of the columns that take the place of the pages, from the first one.</summary>
        internal Func<int, double>? ColumnHeights { get; init; }
    }

    private sealed record ProjectedParallelRegion(double Width, HtmlRenderBoxStyle Style, HtmlRenderFlowBlock Block);
}
