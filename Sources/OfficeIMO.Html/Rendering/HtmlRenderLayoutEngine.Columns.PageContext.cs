using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private readonly Dictionary<IElement, HtmlRenderFlowBlock> _pagedColumnRegions = new();
    // Regions that pages have not reached yet, by the child of the root that holds them.
    private readonly Dictionary<IElement, List<IElement>> _pendingColumnRegions = new();
    private readonly Dictionary<IElement, ColumnPaginationContext> _pagedColumnContexts = new();
    private readonly Dictionary<IElement, ((double, int, int, double, (double, double, double)) Content, double Height)> _balancedColumnHeights = new();
    private readonly HashSet<IElement> _retainedSourceColumnRegions = new();
    private readonly HashSet<IElement> _deferredColumnWrappers = new();
    private ColumnPaginationAttempt? _columnPaginationAttempt;

    private void ResetColumnPagination() {
        _columnFlowBreaks = null;
        _columnPageBreakRegions.Clear();
        _floatPlacements.Clear();
        _pagedColumnHolders.Clear();
        _columnEndedBoxes.Clear();
        _hasColumnBoxes = _hasColumnBoxParts = _columnBoxesContinue = false;
        _columnHeightsBeforePages.Clear();
        _containingHeightsBeforePages.Clear();
        _resumedContent = null;
        _pagedColumnRegions.Clear();
        _movingRowColumns.Clear();
        _pagedColumnsInside.Clear();
        _balancedColumnHeights.Clear();
        _pendingColumnRegions.Clear();
        _pagedColumnContexts.Clear();
        _retainedSourceColumnRegions.Clear();
        _deferredColumnWrappers.Clear();
        _columnPaginationAttempt = null;
        ResetColumnSiblings();
        ResetNestedColumns();
        ResetColumnPlanAhead();
    }

    // Columns with a page break between two of their boxes are laid out for the page they stand on, even when they fit it.
    private readonly HashSet<IElement> _columnPageBreakRegions = new();

    private bool RegisterColumnPageBreaks(IElement element, ColumnFlowBreaks breaks, bool pagedColumnRegion) {
        bool boxBreaks = HasPageBreaksInColumnBoxes(breaks.Children);
        _columnBoxesContinue |= pagedColumnRegion && (boxBreaks || ResolveContinuedColumnBoxes(breaks.Children).Count > 0);
        // Without pages these breaks have nothing to break.
        if (_options.Mode != HtmlRenderMode.Paged || !breaks.HasPageBreaks && !HasNestedPageBreaks(element) && !boxBreaks) return false;
        if (pagedColumnRegion) _columnPageBreakRegions.Add(element);
        else ReportColumnPageBreaks(element);
        return pagedColumnRegion;
    }

    // Where the floats that hold columns stand below the top of the content of the box around them.
    private readonly Dictionary<IElement, (IElement Container, double Y)> _floatPlacements = new();

    private void RecordFloatPlacements(IElement container, HtmlRenderBoxStyle style, IReadOnlyList<InlineFloatPlacement> placements) {
        if (_pagedColumnRegions.Count == 0) return;
        foreach (InlineFloatPlacement placement in placements) {
            CheckCancellation();
            ChargeLayoutOperation("floated column positions");
            if (placement.Run.FloatingBlock!.OwnerElement is { } element && !ReferenceEquals(element, container))
                _floatPlacements[element] = (container, placement.Y - style.MarginTop - style.BorderTopWidth - style.PaddingTop);
        }
    }

    /// <summary>The top of the content of a column region, which can stand in the normal flow or in a float.</summary>
    private bool TryResolveColumnContentOrigin(IElement region, IElement owner, out PositionedPoint origin) {
        origin = PositionedPoint.Zero;
        double y = 0D;
        IElement element = region;
        while (!TryResolveContentOrigin(element, owner, out origin)) {
            IElement? floated = element;
            while (floated != null && !_floatPlacements.ContainsKey(floated)) floated = ReferenceEquals(floated, owner) ? null : floated.ParentElement;
            if (floated == null || !_layoutStyles.TryGetValue(floated, out HtmlRenderBoxStyle? style)) return false;
            double inside = 0D;
            if (!ReferenceEquals(element, floated)) {
                if (!TryResolveContentOrigin(element, floated, out PositionedPoint local)) return false;
                inside = local.Y - style.PaddingTop;
            }
            (IElement container, double top) = _floatPlacements[floated];
            y += inside + top + style.MarginTop + style.BorderTopWidth + style.PaddingTop;
            element = container;
        }
        // The position inside the root already counts its margin and border, but that inside another box does not.
        if (!IsRootLayoutContainer(owner) && !IsAbsoluteDocumentRoot(owner) && _layoutStyles.TryGetValue(owner, out HtmlRenderBoxStyle? ownerStyle))
            y += ownerStyle.MarginTop + ownerStyle.BorderTopWidth;
        origin = new PositionedPoint(origin.X, origin.Y + y);
        return true;
    }

    // The columns that are laid out for their page, and the boxes around them.
    private readonly HashSet<IElement> _pagedColumnHolders = new();

    /// <summary>Whether columns in this block already end where their pages end.</summary>
    private bool HoldsPagedColumns(HtmlRenderFlowBlock block) =>
        block.OwnerElement != null && _pagedColumnHolders.Contains(block.OwnerElement) && HasInternalForcedBreak(block);

    // How much of its own height a column box used before the content that starts a page.
    private readonly Dictionary<(IElement Columns, IElement Content, int Characters, int ColumnPart), double> _columnHeightsBeforePages = new();

    // The parts around spanning headings belong to the outermost columns.
    private int OwnColumnPart(int part) => _columnContentDepth == 0 ? part : 0;

    private void RecordColumnPageStarts(IElement element, HtmlRenderBoxStyle style, IReadOnlyList<HtmlInlineBreakProgress> starts, double consumed) {
        if (!style.ExplicitHeight.HasValue && !style.MinHeight.HasValue) return;
        double edge = style.BorderBox ? style.BorderTopWidth + style.PaddingTop : 0D;
        foreach (HtmlInlineBreakProgress start in starts)
            if (start.OwnerElement != null) _columnHeightsBeforePages[(element, start.OwnerElement, start.LogicalCharacters, OwnColumnPart(start.ColumnPart))] = consumed + edge + start.Offset;
    }

    /// <summary>Leaves columns that go on with new lines on another page the rest of their authored height.</summary>
    private double ResumeColumnHeight(IElement element, IElement? target, int characters, ref HtmlRenderBoxStyle style) {
        int part = OwnColumnPart(_resumedContent?.ColumnPart ?? 0);
        if (target == null || !_columnHeightsBeforePages.TryGetValue((element, target, characters, part), out double consumed)) return 0D;
        style = style.Clone();
        if (style.ExplicitHeight is { } height) style.ExplicitHeight = Math.Max(0D, height - consumed);
        if (style.MinHeight is { } minimum) style.MinHeight = Math.Max(0D, minimum - consumed);
        return consumed;
    }

    // Boxes whose content ends with columns.
    private readonly HashSet<IElement> _columnEndedBoxes = new();

    /// <summary>Lines at the end of columns stay there without the bottom edge of the box around them, as the columns would lose their order.</summary>
    private bool EndsWithColumns(IElement element, IReadOnlyList<FlowPaintLayer> layers) {
        if (_pagedColumnRegions.Count == 0) return false;
        for (int index = layers.Count - 1; index >= 0; index--) {
            if (layers[index].Block.Height <= 0.0001D) continue;
            if (layers[index].Block.OwnerElement is not { } last || !_pagedColumnRegions.ContainsKey(last) && !_columnEndedBoxes.Contains(last)) break;
            _columnEndedBoxes.Add(element);
            return true;
        }
        _columnEndedBoxes.Remove(element);
        return false;
    }

    private void ReportColumnPageBreaks(IElement element) => _diagnostics.Add(ComponentName,
        HtmlRenderDiagnosticCodes.MultiColumnValueUnsupported, "Page breaks inside these columns are not applied.",
        OfficeDiagnosticSeverity.Warning, HtmlRenderStyleResolver.DescribeSource(element), "page breaks in column content");

    private void RegisterPagedColumnRegion(IElement element, HtmlRenderFlowBlock block, double containingWidth, HtmlRenderBoxStyle style, int depth) {
        if (!_pagedColumnRegions.ContainsKey(element)) {
            AddPendingColumnRegion(element);
            RegisterPagedColumnsInside(element);
        }
        _pagedColumnRegions[element] = block;
        _columnRegionInputs[element] = (containingWidth, style.Clone(), depth);
    }

    /// <summary>Whether a page of another height divides columns that already have the heights of their pages.</summary>
    private bool KeepsColumnsOnPage(HtmlRenderFlowBlock block, HtmlCssPageGeometry geometry, IElement? start) =>
        Math.Abs(block.Width - geometry.ContentWidth) <= 0.0001D && PagedColumnsInside(block.OwnerElement).Any(columns =>
            _pagedColumnContexts.ContainsKey(columns) && (start == null || ContainsElementOrSelf(columns, start)));

    /// <summary>
    /// Prepares the columns of a block for a page that continues the block with new lines. Columns above this place are
    /// finished, and the others are divided again from it on.
    /// </summary>
    private void ReopenColumnRegionsFrom(IElement? owner, IElement? start) {
        if (start == null || PagedColumnsInside(owner).Count == 0) return;
        int order = GetDocumentOrder(start);
        foreach (IElement columns in PagedColumnsInside(owner)) {
            ChargeLayoutOperation("continued column regions");
            _pagedColumnContexts.Remove(columns);
            _plannedColumnRegions.Remove(columns);
            if (!ContainsElementOrSelf(columns, start) && GetDocumentOrder(columns) < order) {
                _retainedSourceColumnRegions.Add(columns);
                continue;
            }
            _retainedSourceColumnRegions.Remove(columns);
            _columnPageBreakRegions.Remove(columns);
            AddPendingColumnRegion(columns);
        }
        _deferredColumnWrappers.Clear();
        ForgetColumnSiblings();
        ClearNestedMeasurements();
    }

    private void AddPendingColumnRegion(IElement element) {
        IElement holder = ColumnRegionHolder(element);
        if (!_pendingColumnRegions.TryGetValue(holder, out List<IElement>? pending)) _pendingColumnRegions.Add(holder, pending = new());
        if (!pending.Contains(element)) pending.Add(element);
    }

    private IElement ColumnRegionHolder(IElement element) {
        IElement? root = _document.Body ?? _document.DocumentElement;
        while (element.ParentElement is { } parent && !ReferenceEquals(element, root) && !ReferenceEquals(parent, root)) element = parent;
        return element;
    }

    private List<IElement> PendingColumnRegions(IElement owner) {
        if (!ContainsElementOrSelf(owner, _document.Body ?? _document.DocumentElement))
            return _pendingColumnRegions.TryGetValue(owner, out List<IElement>? regions) ? regions : new();
        return _pendingColumnRegions.Values.SelectMany(regions => regions).ToList();
    }

    /// <summary>
    /// Whether the first content of balanced columns fits the rest of the page. Their unbroken layout can have no common
    /// place for a break, but the columns are filled again for the page.
    /// </summary>
    private static bool StartsWithPagedColumns(HtmlRenderFlowBlock block, double remainingHeight) =>
        block.FirstColumnContentExtent is double extent && extent <= remainingHeight + 0.0001D;

    /// <summary>
    /// Rebuilds the owning flow when an unconsumed column region first reaches a
    /// physical page boundary. Completed placements supply its actual origin,
    /// including collapsed margins and formatting-container offsets.
    /// </summary>
    private bool TryRelayoutBlockForColumns(HtmlRenderFlowBlock block, double offset,
        double available, double pageHeight, int pageNumber, HtmlCssPageGeometry geometry,
        out HtmlRenderFlowBlock reflowed) {
        reflowed = block;
        if (block.OwnerElement == null || available <= 0.0001D || pageHeight <= 0D) return false;
        IElement owner = block.OwnerElement;
        bool absoluteRoot = IsAbsoluteDocumentRoot(owner);
        IElement? target = null;
        double targetContentStart = 0D;
        double targetStart = double.PositiveInfinity;
        double unfragmentedHeight = 0D;
        IElement? misplaced = TakeMisplacedColumnRegion(block, owner, offset, available, pageNumber);
        List<IElement> pending = PendingColumnRegions(owner);
        if (pending.Count == 0 || HasTooManyColumnLayouts(owner)) return false;
        pending.RemoveAll(region => _pagedColumnContexts.ContainsKey(region) || _retainedSourceColumnRegions.Contains(region));
        foreach (IElement region in pending) {
            CheckCancellation();
            ChargeLayoutOperation("column page-boundary discovery");
            var entry = new KeyValuePair<IElement, HtmlRenderFlowBlock>(region, _pagedColumnRegions[region]);
            if (_movingRowColumns.Contains(region) && !TakesPagesFromRow(region)) {
                if (_layoutStyles[region].ColumnFill == "auto" && _retainedSourceColumnRegions.Add(region)) ReportMovingColumns(region);
                continue;
            }
            if (!_layoutStyles.TryGetValue(entry.Key, out HtmlRenderBoxStyle? entryStyle) || TakesPagesFromRow(region)) continue;
            if (!TryLocateColumnRegion(block, owner, region, out double start, out double contentStart)) continue;
            if (start < offset - 0.0001D || start >= offset + available - 0.0001D
                || !ReferenceEquals(region, misplaced) && (entryStyle.ColumnFill != "auto" || ResolveDeclaredColumnContentHeight(entryStyle).HasValue)
                    && !_columnPageBreakRegions.Contains(region) && start + entry.Value.PagedPaintExtent <= offset + available + 0.0001D) continue;
            // Let an earlier authored page or page-name break establish the
            // destination before capturing this region's pagination context.
            // Synthetic overflow breaks inside the region remain eligible.
            if (TryGetNextForcedBreak(block.ForcedBreaks, offset, out HtmlRenderForcedBreak? precedingBreak)
                && precedingBreak!.Offset <= start + 0.0001D) continue;
            // CSS order and grid placement need not follow registration order.
            // Project earlier flows before capturing a later flow's capacity.
            if (start >= targetStart) continue;
            target = entry.Key;
            targetContentStart = contentStart;
            targetStart = start;
            unfragmentedHeight = entry.Value.UnfragmentedHeight ?? entry.Value.Height;
        }
        if (target == null) return false;

        // Earlier column plans retain the page geometry that established their
        // source-to-destination mapping when their ancestor is rebuilt.
        if (_pagedColumnContexts.Any(entry => ContainsElementOrSelf(owner, entry.Key)
            && !ContinuesColumnsOnPage(entry.Value, geometry))) return false;
        if (!IsLaidOutAlone(owner) || FindLayoutGeometry(block, pageNumber, geometry) is not { } layoutGeometry) return false;
        double leading = absoluteRoot || ReferenceEquals(owner, PaginationLayoutRoot(owner)) ? 0D : block.LeadingFlowAdjustment;
        var boundary = new PagedFloatBoundary(offset + available + leading, pageHeight, offset + leading);
        PagedFloatBoundary columnBoundary = boundary.Shift(targetContentStart);
        int columnPageNumber = pageNumber;
        if (TryDeferLeadingColumnWrapper(target, owner, offset, columnBoundary, pageNumber, geometry,
                block.PageName, out double freshContentHeight, out double freshPageHeight)) {
            columnBoundary = new PagedFloatBoundary(freshContentHeight, freshPageHeight);
            columnPageNumber++;
        } else freshPageHeight = pageHeight;
        var attempt = new ColumnPaginationAttempt(target, columnPageNumber, geometry, freshPageHeight,
            block.PageName, columnBoundary, unfragmentedHeight);
        _columnPaginationAttempt = attempt;
        _columnRelayoutOwner = owner;
        MarkColumnHolders(target, _pagedColumnHolders);
        try {
            if (columnPageNumber == pageNumber)
                PlanFollowingColumnRegions(block, owner, attempt, targetStart, targetContentStart, pending);
            attempt.Context = null;
            SetActivePageGeometry(layoutGeometry);
            HtmlRenderFlowBlock candidate = LayoutPagedBlockAgain(block, owner, layoutGeometry, offset, available, pageHeight);
            // A short fixed box or an unsupported geometry retains source
            // layout. Keep the rebuilt owner and continue discovery so that
            // this fallback cannot hide an eligible parallel sibling. Each
            // retained region is attempted only once in this layout pass.
            if (attempt.Context == null) {
                _retainedSourceColumnRegions.Add(target);
                if (_columnPageBreakRegions.Contains(target)) ReportColumnPageBreaks(target);
            }
            else _pagedColumnContexts.Add(target, attempt.Context);
            reflowed = candidate;
            return true;
        } finally {
            SetActivePageGeometry(geometry);
            _columnPaginationAttempt = null;
            _changedColumnHolders.Clear();
        }
    }

    /// <summary>
    /// Carries an unconsumed ordinary wrapper's leading decoration with its first
    /// column content, instead of leaving that decoration before a synthetic break.
    /// </summary>
    private bool TryDeferLeadingColumnWrapper(IElement target, IElement owner, double consumed,
        PagedFloatBoundary boundary, int pageNumber, HtmlCssPageGeometry geometry, string? pageName,
        out double freshContentHeight, out double freshPageHeight) {
        freshContentHeight = 0D;
        freshPageHeight = boundary.PageHeight;
        if (!_normalFlowPlacements.TryGetValue(target, out NormalFlowPlacement? placement)
            || Math.Abs(placement.Y) > 0.0001D
            || !_layoutStyles.TryGetValue(target, out HtmlRenderBoxStyle? targetStyle)
            || targetStyle.ExplicitHeight.HasValue
            || Math.Abs(targetStyle.MarginTop) > 0.0001D
            || targetStyle.BorderTopWidth + targetStyle.PaddingTop > 0.0001D
            || !_layoutStyles.TryGetValue(placement.Parent, out HtmlRenderBoxStyle? wrapper)
            || wrapper.Display is not ("block" or "flow-root")
            || wrapper.ExplicitHeight.HasValue && !wrapper.AutoHeightLayoutStretch
            || IsRootLayoutContainer(placement.Parent)
            || !TryResolveColumnContentOrigin(placement.Parent, owner, out PositionedPoint origin)) return false;
        double inset = wrapper.BorderTopWidth + wrapper.PaddingTop;
        double start = origin.Y - wrapper.MarginTop - inset;
        HtmlCssPageGeometry next = _pageRules.ResolveGeometry(pageNumber + 1, pageName, _options);
        freshPageHeight = ResolvePageBodyContentHeight(pageNumber + 1, next);
        freshContentHeight = freshPageHeight - inset;
        if (start < consumed - 0.0001D || inset <= 0.0001D && Math.Abs(wrapper.MarginTop) <= 0.0001D
            || freshContentHeight <= 0.0001D
            || !_pagedColumnRegions.TryGetValue(target, out HtmlRenderFlowBlock? source)
            || FindFragmentEnd(source, 0D, boundary.RemainingHeight, fullPageHeight: boundary.PageHeight) > 0.0001D
            || FindFragmentEnd(source, 0D, freshContentHeight, fullPageHeight: freshPageHeight) <= 0.0001D
            || !SameParallelPages(geometry, next)) return false;
        _deferredColumnWrappers.Add(placement.Parent);
        return true;
    }

    private sealed record ColumnPaginationContext(PagedFloatBoundary Boundary, int PageNumber,
        HtmlCssPageGeometry Geometry, double PageHeight, double Width, string? PageName, double UnfragmentedHeight) {
        /// <summary>Whether the columns stand in a flex or grid row, whose items keep their width on every page.</summary>
        internal bool KeepsWidth { get; init; }
    }

    /// <summary>Whether the columns keep their lines on a page. The columns of each page have a height of their own.</summary>
    private static bool ContinuesColumnsOnPage(ColumnPaginationContext context, HtmlCssPageGeometry geometry) =>
        context.KeepsWidth || Math.Abs(context.Geometry.ContentWidth - geometry.ContentWidth) <= 0.0001D;

    private sealed class ColumnPaginationAttempt {
        internal ColumnPaginationAttempt(IElement element, int pageNumber, HtmlCssPageGeometry geometry,
            double pageHeight, string? pageName, PagedFloatBoundary boundary, double unfragmentedHeight) {
            Element = element;
            PageNumber = pageNumber;
            Geometry = geometry;
            PageHeight = pageHeight;
            PageName = pageName;
            Boundary = boundary;
            UnfragmentedHeight = unfragmentedHeight;
        }
        internal IElement Element { get; }
        internal int PageNumber { get; }
        internal HtmlCssPageGeometry Geometry { get; }
        internal double PageHeight { get; }
        internal string? PageName { get; }
        internal PagedFloatBoundary Boundary { get; }
        internal double UnfragmentedHeight { get; }
        internal bool KeepsWidth { get; init; }
        internal ColumnPaginationContext? Context { get; set; }
    }
}
