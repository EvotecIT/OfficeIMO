using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private readonly HashSet<IElement> _constrainedOverflowElements = new();
    private readonly HashSet<IElement> _constrainedPaintOverflowElements = new();
    private readonly HashSet<IElement> _projectedConstrainedOwners = new();
    private ConstrainedSourceProjection? _constrainedSourceProjection;
    private int _specializedPageSourceDepth;
    private int _tablePageSourceDepth = -1;

    private void ResetConstrainedSourceProjection() {
        _constrainedOverflowElements.Clear();
        _constrainedPaintOverflowElements.Clear();
        _projectedConstrainedOwners.Clear();
        _constrainedSourceProjection = null;
        _specializedPageSourceDepth = 0;
        _tablePageSourceDepth = -1;
    }

    private void RememberConstrainedOverflow(IElement element, bool ownsConstrainedSource, HtmlRenderFlowBlock block) {
        if (_constrainedSourceProjection != null || _options.Mode != HtmlRenderMode.Paged) return;
        ChargeLayoutOperation("constrained source registration");
        if (!ownsConstrainedSource) {
            _constrainedOverflowElements.Remove(element);
            _constrainedPaintOverflowElements.Remove(element);
            return;
        }
        _constrainedOverflowElements.Add(element);
        if (block.PagedPaintExtent > block.Height + 0.0001D) _constrainedPaintOverflowElements.Add(element);
        else _constrainedPaintOverflowElements.Remove(element);
    }

    /// <summary>Keeps constrained entry controls with their following-flow allocation before root blocks paginate separately.</summary>
    private bool RequiresConstrainedEntryProjectionSurface(IReadOnlyList<HtmlRenderFlowBlock> children) {
        HashSet<IElement>? constrainedOwners = null;
        foreach (HtmlRenderFlowBlock child in children) {
            CheckCancellation();
            ChargeLayoutOperations(1L + child.ForcedBreaks.Count, "constrained root-entry source selection");
            if (child.OwnerElement is not { } owner || !child.ForcedBreaks.Any(item =>
                item.Target == HtmlPageBreakTarget.Page && !item.ChangesPageName
                    && item.Edge == HtmlRenderBreakEdge.Interior && Math.Abs(item.Offset) <= 0.0001D)) continue;
            if ((constrainedOwners ??= ResolveConstrainedOwners()).Contains(owner)) return true;
        }
        return false;
    }

    /// <summary>The constrained elements and all their ancestors.</summary>
    private HashSet<IElement> ResolveConstrainedOwners() {
        var owners = new HashSet<IElement>();
        foreach (IElement constrained in _constrainedOverflowElements) {
            for (IElement? element = constrained; element != null && owners.Add(element); element = element.ParentElement) {
                CheckCancellation();
                ChargeLayoutOperation("constrained root-entry owner selection");
            }
        }
        return owners;
    }

    /// <summary>An element and its descendants in document order.</summary>
    private IEnumerable<IElement> EnumerateElements(IElement owner, string source) {
        var pending = new Stack<IElement>();
        pending.Push(owner);
        while (pending.Count > 0) {
            CheckCancellation();
            ChargeLayoutOperation(source);
            IElement element = pending.Pop();
            yield return element;
            INodeList nodes = element.ChildNodes;
            for (int index = nodes.Length - 1; index >= 0; index--) {
                if (nodes[index] is IElement child) pending.Push(child);
            }
        }
    }

    private static bool HasOrdinaryFragmentSource(HtmlRenderVisual visual) => !visual.IsOutOfFlowPaint
        && !IsFragmentableBackgroundPaint(visual)
        && (visual is HtmlRenderText or HtmlRenderImage or HtmlRenderDrawing or HtmlRenderFormField
            or HtmlRenderShape { IsAtomicReplacedPlaceholder: true }
            || GetGroupChildren(visual) is { } children && children.Any(HasOrdinaryFragmentSource));

    private static bool IsAtomicPaginationOwner(HtmlRenderBoxStyle style) =>
        style.OverflowY != "visible" || style.ClipPath != "none" || style.Clip != "auto";

    private OrdinaryPageSourceScope EnterOrdinaryPageSource(HtmlRenderBoxStyle style, bool isRowItem = false) => new(this,
        style.Display is "flex" or "inline-flex" or "grid" or "inline-grid" or "table" or "inline-table"
        || HasMultiColumnLayout(style) || style.FloatSide != "none" || ShouldExtractOutOfFlow(style), isRowItem: isRowItem);

    /// <summary>Leaves table cuts with their canonical owner while retaining visible cell-content extents.</summary>
    private OrdinaryPageSourceScope EnterTablePageSource() => new(this, specialized: true, tableOwner: true);

    /// <summary>Rebuilds independent ordinary sources against the physical page bands before flattening paint.</summary>
    private bool TryRelayoutConstrainedOverflow(HtmlRenderFlowBlock block, double available,
        double pageHeight, int pageNumber, HtmlCssPageGeometry geometry, out HtmlRenderFlowBlock reflowed,
        bool onlyPaintOverflow = false) {
        reflowed = block;
        IElement? owner = block.OwnerElement;
        CheckCancellation();
        ChargeLayoutOperations(block.ForcedBreaks.Count, "constrained source forced-entry eligibility");
        if (owner == null || available <= 0.0001D || pageHeight <= 0D
            || (block.Height <= available + 0.0001D && !block.ForcedBreaks.Any(item => IsForcedPageBreak(item.Target)))
            || _projectedConstrainedOwners.Contains(owner)) return false;
        CheckCancellation();
        IElement[] targets = _constrainedOverflowElements.Count == 0 ? Array.Empty<IElement>()
            : EnumerateElements(owner, "constrained source owner selection").Where(_constrainedOverflowElements.Contains).ToArray();
        // Floats that moved to the next page already have their place. Only content that overflows its box is worth another layout.
        if (targets.Length == 0 || onlyPaintOverflow && !targets.Any(_constrainedPaintOverflowElements.Contains)) return false;
        IElement root = PaginationRoot(owner);
        bool isRoot = ReferenceEquals(owner, root);
        if (!isRoot && !ReferenceEquals(owner.ParentElement, root)) return false;
        _projectedConstrainedOwners.Add(owner);
        string? boundary = ContainsParallelRangeTable(block.Visuals)
            ? "table-formatting-source-owner" : ResolveConstrainedProjectionBoundary(owner);
        // Specialized owners retain their established planner and state. Do not
        // enter a speculative rebuild and then restore only part of its caches.
        ChargeLayoutOperations(block.ForcedBreaks.Count, "constrained source forced-boundary qualification");
        // The outer paginator has already applied side controls at the source
        // entry. Interior side events still require their existing fallback.
        boundary ??= block.ForcedBreaks.Any(item => item.ChangesPageName
            || (item.Target is HtmlPageBreakTarget.Left or HtmlPageBreakTarget.Right)
                && (item.Offset > 0.0001D || item.Edge != HtmlRenderBreakEdge.Leading))
                ? "internal-forced-source-break" : null;
        if (boundary != null) {
            ChargeLayoutOperations(targets.Length, "constrained overflow boundary qualification");
            if (targets.Any(_constrainedPaintOverflowElements.Contains))
                ReportConstrainedProjectionBoundary(block, boundary);
            return false;
        }
        var targetAncestors = new HashSet<IElement>();
        foreach (IElement target in targets) {
            for (IElement? parent = target.ParentElement; parent != null; parent = parent.ParentElement) {
                CheckCancellation();
                ChargeLayoutOperation("constrained source ancestor ownership");
                if (!targetAncestors.Add(parent) || ReferenceEquals(parent, owner)) break;
            }
        }
        var context = new ConstrainedSourceProjection(targetAncestors, geometry, pageNumber, pageHeight,
            block.PageName, boundary);
        double leading = isRoot ? 0D : block.LeadingFlowAdjustment;
        HtmlRenderBoxStyle rootStyle = ResolveRootStyle(root, geometry.ContentWidth);
        HtmlRenderBoxStyle style = isRoot ? rootStyle : ResolveTopLevelBlockStyle(owner, geometry.ContentWidth, rootStyle);
        StartRecordingLayoutState();
        LayoutStateCheckpoint original = CaptureLayoutState();
        bool accepted = false;
        _constrainedSourceProjection = context;
        try {
            var physical = new PagedFloatBoundary(available + leading, pageHeight);
            HtmlRenderFlowBlock candidate = isRoot
                ? LayoutRootElement(root, geometry.ContentWidth, rootStyle, pageBoundary: physical)
                : LayoutElement(owner, geometry.ContentWidth, style, rootStyle, 1, pageBoundary: physical)
                    .AdjustLeadingFlowSpace(leading);
            if (context.FailedReason != null) {
                if (context.NeedsProjection) ReportConstrainedProjectionBoundary(block, context.FailedReason);
                return false;
            }
            if (!context.Changed) return false;
            reflowed = candidate;
            accepted = true;
            return true;
        } finally {
            _constrainedSourceProjection = null;
            if (!accepted) RollBackLayoutState(original);
            StopRecordingLayoutState();
        }
    }

    private void ReportConstrainedProjectionBoundary(HtmlRenderFlowBlock block, string reason) =>
        _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.ConstrainedOverflowPaginationPending,
            "Constrained overflow retained shared pagination outside the qualified independent ordinary-flow projection.",
            OfficeDiagnosticSeverity.Warning, block.Source, reason);

    private string? ResolveConstrainedProjectionBoundary(IElement owner) {
        bool positioned = false;
        foreach (IElement element in EnumerateElements(owner, "constrained projection formatting boundary")) {
            positioned |= !IsRootWrapper(element)
                && (_registeredAbsoluteElements.Contains(element) || _registeredFixedElements.Contains(element));
            if (!_layoutStyles.TryGetValue(element, out HtmlRenderBoxStyle? style)) continue;
            // The content is placed before its box adds the edges that every part repeats.
            if (style.BoxDecorationBreak == "clone" && style.VerticalInsets > 0D) return "cloned-box-decoration-source-owner";
            if (style.WritingMode != "horizontal-tb" || HasMultiColumnLayout(style)
                || style.Display is "flex" or "inline-flex" or "grid" or "inline-grid" or "table" or "inline-table"
                || style.FloatSide != "none" || (ShouldExtractOutOfFlow(style) && !IsRootWrapper(element))
                || style.UsedTransform != "none" || style.UsedIndividualScale != "none")
                return "independent-formatting-or-positioned-source-owner";
        }
        return positioned ? "positioned-source-owner" : null;

        // The root itself is rebuilt by LayoutRootElement. Nested positioned
        // boxes still own independent paint and cannot share this projection.
        bool IsRootWrapper(IElement element) => ReferenceEquals(owner, element) && IsAbsoluteDocumentRoot(owner);
    }

    private ConstrainedProjectionScope EnterConstrainedProjection(HtmlRenderBoxStyle style) =>
        new(_constrainedSourceProjection, IsAtomicPaginationOwner(style));

    /// <summary>Uses the canonical fragment planner; inserted gaps occupy destination space, not extra CSS height.</summary>
    private HtmlRenderFlowBlock ProjectOrdinaryContent(HtmlRenderFlowBlock source, PagedFloatBoundary boundary,
        IReadOnlyList<FlowPaintLayer>? childSources, bool allowsInteriorRelayout,
        out double entryGap, out ConstrainedInteriorGap? interiorGap,
        out double forcedFollowingMinimum) {
        entryGap = 0D;
        interiorGap = null;
        forcedFollowingMinimum = 0D;
        ConstrainedSourceProjection? context = _constrainedSourceProjection;
        if (context == null || context.FailedReason != null || source.PagedPaintExtent <= 0.0001D) return source;
        double available = boundary.RemainingHeight;
        int pageNumber = context.PageNumber + SkipPages(ref available, context.PageHeight);
        // Every page is planned against the source, so a gap costs nothing until all of them are inserted together.
        // Shift is what the gaps so far move the rest of the content down.
        HtmlRenderFlowBlock projected = source;
        HtmlRenderFlowBlock? paged = null;
        var gaps = new List<PagedSourceGap>();
        Dictionary<object, int>? realizedBoundaries = null;
        Dictionary<INode, INode>? childEntries = null;
        double shift = 0D;
        var consumedBoundaries = new HashSet<object>();
        double cursor = 0D;
        while (cursor < projected.PagedPaintExtent - 0.0001D) {
            CheckCancellation();
            ChargeLayoutOperation("constrained ordinary source fragment");
            if (!IsProjectedPage(context, pageNumber)) {
                context.FailedReason = "different-page-geometry-or-reserved-body-space";
                return source;
            }
            double remaining = projected.PagedPaintExtent - cursor;
            bool hasForcedBoundary = TryGetNextForcedBreak(projected.ForcedBreaks, cursor, out HtmlRenderForcedBreak? forcedBreak,
                    out int inspectedBreaks, consumedBoundaries)
                && (forcedBreak!.Offset < projected.PagedPaintExtent - 0.0001D
                    || forcedBreak!.IsAfter && !forcedBreak.Projected);
            ChargeLayoutOperations(inspectedBreaks, "constrained authored-boundary cursor");
            if (remaining <= available + 0.0001D && !hasForcedBoundary) break;
            paged ??= projected.ForPagination();
            bool atStart = cursor + shift <= 0.0001D;
            bool movesOwnKeep = atStart && source.AvoidBreakInside
                && !hasForcedBoundary
                && source.PagedPaintExtent <= context.PageHeight + 0.0001D
                && remaining > available + 0.0001D;
            if (!TryCutOrdinaryPage(context, paged, cursor, available, atStart, movesOwnKeep, consumedBoundaries, out OrdinaryPageCut page)) {
                context.FailedReason = "forced-or-repeated-source-fragment";
                return source;
            }
            double cut = page.Cut;
            double gap = page.Gap;
            object? projectedForcedBoundary = page.Boundary;
            if (gap > 0.0001D) {
                context.NeedsProjection = true;
                if (context.UnsupportedBoundary != null) {
                    context.FailedReason = context.UnsupportedBoundary;
                    return source;
                }
                if (page.TerminalOwnedAfter) {
                    // No following child needs translation. Keep the terminal
                    // source's paint and line facts at their owned positions;
                    // only its after boundary advances following normal flow.
                    InsertGaps(ref cursor);
                    paged = null;
                    double destination = cursor + available;
                    ChargeLayoutOperations(projected.ForcedBreaks.Count, "constrained terminal after-boundary projection");
                    projected = projected.WithVisuals(projected.Visuals,
                        pagedPaintExtent: Math.Max(projected.PagedPaintExtent, destination),
                        forcedBreaks: projected.ForcedBreaks.Select(item => {
                            CheckCancellation();
                            return ReferenceEquals(item.Boundary, projectedForcedBoundary) ? item.ProjectAt(destination) : item;
                        }));
                    cut = destination;
                } else if (page.MovesEntry) {
                    // No content entered this box. The gap belongs before the
                    // complete CSS box and therefore advances its following flow.
                    entryGap += gap;
                } else {
                    // Once a gap is inside the content, the children no longer stand where they were laid out.
                    if (!page.InitialEmptyRun && childSources != null && (page.Overlap != null || allowsInteriorRelayout && shift == 0D)
                        && FindChildEntry(page.Overlap, cut) is { } entry) {
                        interiorGap = new ConstrainedInteriorGap(entry, gap);
                        return source;
                    }
                    gaps.Add(new PagedSourceGap(cut, gap, cut < projected.Height - 0.0001D ? gap : 0D,
                        page.Plan == null ? null : ResolvePagedBackgroundWindow(cursor, page.Plan), projectedForcedBoundary, page.InitialEmptyRun));
                    shift += gap;
                    // The breaks of an initial empty run have left their place, so the next page is planned without them.
                    if (page.InitialEmptyRun) InsertGaps(ref cut);
                }
                context.Changed = true;
            } else if (projectedForcedBoundary != null) {
                (realizedBoundaries ??= new Dictionary<object, int>())[projectedForcedBoundary] = gaps.Count;
                context.Changed = true;
            }
            if (projectedForcedBoundary != null) consumedBoundaries.Add(projectedForcedBoundary);
            cursor = cut;
            available = context.PageHeight;
            pageNumber++;
        }
        InsertGaps(ref cursor);
        foreach (HtmlRenderForcedBreak item in projected.ForcedBreaks) {
            CheckCancellation();
            ChargeLayoutOperation("constrained authored following-flow boundary");
            if (item.IsAfter && item.Projected && item.AdvancesFollowingFlow)
                forcedFollowingMinimum = Math.Max(forcedFollowingMinimum, item.Offset);
        }
        return projected;

        void InsertGaps(ref double position) {
            if (gaps.Count > 0 || realizedBoundaries != null) projected = InsertPagedSourceGaps(projected, gaps, false, realizedBoundaries);
            position += shift;
            shift = 0D;
            gaps.Clear();
            realizedBoundaries = null;
            paged = null;
        }

        INode? FindChildEntry(OrdinaryFlowBoundary? boundary, double cut) {
            if (boundary != null) {
                if (boundary.FollowingSourceEntry is not { } following) return null;
                if (childEntries == null) {
                    childEntries = new Dictionary<INode, INode>();
                    foreach (FlowPaintLayer child in childSources!) {
                        ChargeLayoutOperation("constrained interior child-entry ownership");
                        if (EntryOf(child) is { } node) childEntries[node] = node;
                    }
                }
                return childEntries.TryGetValue(following, out INode? found) ? found : null;
            }
            foreach (FlowPaintLayer child in childSources!) {
                CheckCancellation();
                ChargeLayoutOperation("constrained interior child-entry ownership");
                if (Math.Abs(child.Y - cut) <= 0.0001D && EntryOf(child) is { } node) return node;
            }
            return null;
        }

        static INode? EntryOf(FlowPaintLayer child) => child.Block.PagedPaintExtent > 0.0001D
            ? child.Block.SourceEntryNode ?? child.Block.OwnerElement : null;
    }

    /// <summary>Skips the pages before a source that starts further down, and returns their number.</summary>
    private int SkipPages(ref double available, double pageHeight) {
        if (available > 0.0001D) return 0;
        double pages = Math.Floor(-available / pageHeight) + 1D;
        available += pages * pageHeight;
        if (!(pages < _options.MaxPages))
            throw new OfficeLimitExceededException(OfficeLimitOwners.Html, "MaxPages", _options.MaxPages, message: "HTML rendering exceeded the configured maximum page count.");
        return (int)pages;
    }

    /// <summary>Whether a page has the size and the reserved space that the projection was started with.</summary>
    private bool IsProjectedPage(ConstrainedSourceProjection context, int pageNumber) {
        if (pageNumber > _options.MaxPages)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Html, "MaxPages", _options.MaxPages, message: "HTML rendering exceeded the configured maximum page count.");
        HtmlCssPageGeometry geometry = _pageRules.ResolveGeometry(pageNumber, context.PageName, _options);
        return SamePageGeometry(context.Geometry, geometry)
            && Math.Abs(context.PageHeight - ResolvePageBodyContentHeight(pageNumber, geometry)) <= 0.0001D;
    }

    /// <summary>Finds where a page of an ordinary source ends. False means that its fragment is forced or repeats table rows.</summary>
    private bool TryCutOrdinaryPage(ConstrainedSourceProjection context, HtmlRenderFlowBlock paged, double cursor, double available,
        bool atStart, bool movesOwnKeep, ISet<object> consumedBoundaries, out OrdinaryPageCut page) {
        page = default;
        PagedBlockFragment? plan = movesOwnKeep ? null
            : PlanPagedFragment(paged, cursor, available, context.PageHeight,
                canForceFragment: available >= context.PageHeight - 0.0001D, consumedBoundaries: consumedBoundaries);
        if (plan?.Forced == true || plan?.Header != null || plan?.Footer != null) return false;
        double cut = plan?.End ?? cursor;
        HtmlRenderForcedBreak? authored = plan?.AuthoredBreak;
        OrdinaryFlowBoundary? overlap = authored?.Boundary is OrdinaryFlowBoundary { PrecedingPaintOverhang: true } owned ? owned : null;
        bool atEntry = atStart && cut <= 0.0001D;
        bool initialEmptyRun = atEntry && authored is { Target: HtmlPageBreakTarget.Page, Edge: HtmlRenderBreakEdge.Interior,
            IsAfter: true, AdvancesFollowingFlow: false };
        bool terminalOwnedAfter = overlap is { FollowingSourceEntry: null }
            && authored is { Target: HtmlPageBreakTarget.Page, Edge: HtmlRenderBreakEdge.Trailing, IsAfter: true };
        page = new OrdinaryPageCut(plan, cut, available - (cut - cursor), authored?.Boundary, overlap, initialEmptyRun, terminalOwnedAfter,
            MovesEntry: atEntry && !initialEmptyRun && overlap == null);
        return true;
    }

    /// <param name="Plan">The fragment of the page, or null when the whole content moves.</param>
    /// <param name="Cut">The source offset where the page ends.</param>
    /// <param name="Gap">The space that is left on the page.</param>
    /// <param name="Boundary">The authored break that ends the page.</param>
    /// <param name="Overlap">That break, when content before it paints past it.</param>
    /// <param name="InitialEmptyRun">Whether the page ends in empty content at the start.</param>
    /// <param name="TerminalOwnedAfter">Whether the break follows the last content.</param>
    /// <param name="MovesEntry">Whether no content fits, so the space belongs before the box.</param>
    private readonly record struct OrdinaryPageCut(PagedBlockFragment? Plan, double Cut, double Gap, object? Boundary,
        OrdinaryFlowBoundary? Overlap, bool InitialEmptyRun, bool TerminalOwnedAfter, bool MovesEntry);

    private sealed class ConstrainedSourceProjection {
        internal ConstrainedSourceProjection(HashSet<IElement> targetAncestors, HtmlCssPageGeometry geometry,
            int pageNumber, double pageHeight, string? pageName, string? unsupportedBoundary) {
            TargetAncestors = targetAncestors;
            Geometry = geometry;
            PageNumber = pageNumber;
            PageHeight = pageHeight;
            PageName = pageName;
            UnsupportedBoundary = unsupportedBoundary;
        }
        internal HashSet<IElement> TargetAncestors { get; }
        internal HashSet<IElement> EntryRelayoutOwners { get; } = new();
        internal Stack<ConstrainedInteriorRelayoutFrame> InteriorRelayoutFrames { get; } = new();
        internal HtmlCssPageGeometry Geometry { get; }
        internal int PageNumber { get; }
        internal double PageHeight { get; }
        internal string? PageName { get; }
        internal string? UnsupportedBoundary { get; }
        internal int AtomicDepth { get; set; }
        internal bool Changed { get; set; }
        internal bool NeedsProjection { get; set; }
        internal string? FailedReason { get; set; }
    }

    private sealed class ConstrainedProjectionScope : IDisposable {
        private readonly ConstrainedSourceProjection? _context;
        private readonly bool _atomic;
        internal ConstrainedProjectionScope(ConstrainedSourceProjection? context, bool atomic) {
            _context = context;
            _atomic = context != null && atomic;
            // Each ordinary child establishes its own physical entry before
            // its ancestor imports the child's source. This keeps an overflow
            // stream independent of a later sibling's page-entry spacing.
            CanProject = context != null && context.AtomicDepth == 0 && !atomic;
            CanProjectAtomic = context != null && context.AtomicDepth == 0 && atomic;
            if (_atomic) context!.AtomicDepth++;
        }
        internal bool CanProject { get; }
        internal bool CanProjectAtomic { get; }
        public void Dispose() {
            if (_atomic) _context!.AtomicDepth--;
        }
    }

    private sealed class OrdinaryPageSourceScope : IDisposable {
        private readonly HtmlRenderLayoutEngine _engine;
        private readonly bool _specialized;
        private readonly bool _tableOwner;
        private readonly int _previousTableDepth;
        internal OrdinaryPageSourceScope(HtmlRenderLayoutEngine engine, bool specialized, bool tableOwner = false, bool isRowItem = false) {
            _engine = engine;
            _specialized = specialized;
            _tableOwner = tableOwner;
            _previousTableDepth = engine._tablePageSourceDepth;
            if (specialized) engine._specializedPageSourceDepth++;
            if (tableOwner) engine._tablePageSourceDepth = engine._specializedPageSourceDepth;
            IsOrdinary = engine._specializedPageSourceDepth == 0;
            // A nested flex/grid/float/column owner must not inherit permission
            // from its enclosing table. A nested table establishes its own cuts.
            // Pages divide the items of rows one by one, also below their own height.
            RetainsConstrainedPaint = IsOrdinary || isRowItem
                || engine._tablePageSourceDepth == engine._specializedPageSourceDepth;
        }
        internal bool IsOrdinary { get; }
        internal bool RetainsConstrainedPaint { get; }
        public void Dispose() {
            if (_tableOwner) _engine._tablePageSourceDepth = _previousTableDepth;
            if (_specialized) _engine._specializedPageSourceDepth--;
        }
    }
}
