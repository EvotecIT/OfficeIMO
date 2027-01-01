using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private const int InitialColumnPlanAhead = 8;
    // How a column region was laid out last, to lay it out alone for the page it is expected on.
    private readonly Dictionary<IElement, (double Width, HtmlRenderBoxStyle Style, int Depth)> _columnRegionInputs = new();
    // Regions that already have the columns of a page that pagination did not reach yet, in document order.
    private readonly List<IElement> _plannedColumnRegions = new();
    // Boxes that the next layout may not take from the previous one.
    private readonly HashSet<IElement> _changedColumnHolders = new();
    private int _columnPlanAhead = InitialColumnPlanAhead;

    private void ResetColumnPlanAhead() {
        _columnRegionInputs.Clear();
        _plannedColumnRegions.Clear();
        _changedColumnHolders.Clear();
        _columnPlanAhead = InitialColumnPlanAhead;
    }

    private void MarkColumnHolders(IElement region, HashSet<IElement> holders) {
        for (IElement? holder = region; holder != null && holders.Add(holder); holder = holder.ParentElement) { }
    }

    /// <summary>The place of a column region in its top-level block, and of its content before leading margins collapse.</summary>
    private bool TryLocateColumnRegion(HtmlRenderFlowBlock block, IElement owner, IElement region, out double start, out double contentStart) {
        start = contentStart = 0D;
        if (!ContainsElementOrSelf(owner, region) || !_layoutStyles.TryGetValue(region, out HtmlRenderBoxStyle? style)) return false;
        bool absoluteRoot = IsAbsoluteDocumentRoot(owner);
        if (ReferenceEquals(owner, region)) {
            // The absolute root's padding edge already includes its inset, margin and border.
            double paddingOrigin = absoluteRoot ? _absoluteRootPaddingOrigin : style.MarginTop + style.BorderTopWidth;
            contentStart = paddingOrigin + style.PaddingTop;
            return true;
        }
        if (!TryResolveColumnContentOrigin(region, owner, out PositionedPoint origin)) return false;
        contentStart = origin.Y + (absoluteRoot ? _absoluteRootPaddingOrigin : 0D);
        start = contentStart - style.MarginTop - style.BorderTopWidth - style.PaddingTop
            - (IsRootLayoutContainer(owner) ? 0D : block.LeadingFlowAdjustment);
        return true;
    }

    /// <summary>
    /// Checks the regions that were planned for the page that starts now. The first one that stands elsewhere is returned.
    /// It and those after it lose their plan and have to be laid out again.
    /// </summary>
    private IElement? TakeMisplacedColumnRegion(HtmlRenderFlowBlock block, IElement owner, double offset, double available, int pageNumber) {
        int index = 0;
        for (; index < _plannedColumnRegions.Count; index++) {
            CheckCancellation();
            ChargeLayoutOperation("planned column position");
            IElement region = _plannedColumnRegions[index];
            if (!TryLocateColumnRegion(block, owner, region, out double start, out double contentStart)) {
                _plannedColumnRegions.RemoveAt(index--);
                continue;
            }
            if (start >= offset + available - 0.0001D) break;
            ColumnPaginationContext context = _pagedColumnContexts[region];
            double leading = IsRootLayoutContainer(owner) ? 0D : block.LeadingFlowAdjustment;
            if (start >= offset - 0.0001D && context.PageNumber == pageNumber
                && Math.Abs(context.Boundary.RemainingHeight - (offset + available + leading - contentStart)) <= 0.01D) continue;
            foreach (IElement later in _plannedColumnRegions.Skip(index)) {
                _pagedColumnContexts.Remove(later);
                MarkColumnHolders(later, _changedColumnHolders);
                AddPendingColumnRegion(later);
            }
            _plannedColumnRegions.Clear();
            _columnPlanAhead = 1;
            return region;
        }
        _plannedColumnRegions.RemoveRange(0, index);
        return null;
    }

    /// <summary>
    /// A region that ends in full columns ends its pages at known places, so the next regions on its last page can be
    /// planned with it. One layout of the block around them then serves them all, instead of one for each region.
    /// </summary>
    private void PlanFollowingColumnRegions(HtmlRenderFlowBlock block, IElement owner, ColumnPaginationAttempt first,
        double targetStart, double targetContentStart, IReadOnlyList<IElement> pending) {
        if (pending.Count < 2 || _pageContinuation is { } resumed && ContainsElementOrSelf(first.Element, resumed.Progress.OwnerElement) || !StandsInBlockFlow(first.Element, owner)) return;
        double[] breaks = block.ForcedBreaks.Where(item => IsForcedPageBreak(item.Target)).Select(item => item.Offset).OrderBy(offset => offset).ToArray();
        ChargeLayoutOperations(breaks.Length, "authored breaks between columns");
        ColumnPaginationAttempt current = first;
        double shift = 0D, start = targetStart, contentStart = targetContentStart;
        double pageStart = contentStart + first.Boundary.FragmentStart;
        int position = 0;
        while (position < pending.Count && !ReferenceEquals(pending[position], first.Element)) position++;
        int limit = _columnPlanAhead;
        _columnPlanAhead = (int)Math.Min(int.MaxValue / 2, _columnPlanAhead * 2L);
        for (int planned = 0; ; ) {
            IElement region = current.Element;
            double sourceHeight = _pagedColumnRegions[region].Height;
            if (!TryLayoutPlannedColumns(current, out HtmlRenderFlowBlock result)) return;
            if (planned++ > 0) {
                _pagedColumnContexts.Add(region, current.Context!);
                _plannedColumnRegions.Add(region);
                MarkColumnHolders(region, _changedColumnHolders);
                MarkColumnHolders(region, _pagedColumnHolders);
            }
            // The columns have to fill their pages up to the end, so that the last page starts at a known place.
            double expected = current.Boundary.RemainingHeight;
            int page = current.PageNumber;
            double pageHeight = current.PageHeight;
            HtmlCssPageGeometry geometry = current.Geometry;
            foreach (HtmlRenderForcedBreak item in result.ForcedBreaks) {
                if (item.Target != HtmlPageBreakTarget.Page || Math.Abs(item.Offset - ContentTop(region) - expected) > 0.01D) return;
                pageStart = contentStart + shift + expected;
                geometry = _pageRules.ResolveGeometry(++page, current.PageName, _options);
                // The rest of the block is laid out again for a page of another size.
                if (!SameParallelPages(current.Geometry, geometry)) return;
                expected += pageHeight = ResolvePageBodyContentHeight(page, geometry);
            }
            shift += result.Height - sourceHeight;
            double end = start + sourceHeight;
            ColumnPaginationAttempt? next = null;
            while (next == null) {
                CheckCancellation();
                ChargeLayoutOperation("following column region");
                if (planned > limit || ++position >= pending.Count) return;
                IElement candidate = pending[position];
                HtmlRenderFlowBlock source = _pagedColumnRegions[candidate];
                if (TakesPagesFromRow(candidate) || !StandsInBlockFlow(candidate, owner) || !TryLocateColumnRegion(block, owner, candidate, out double candidateStart, out double candidateContent)
                    || candidateStart < end - 0.0001D) return;
                int authored = Array.BinarySearch(breaks, end - 0.0001D);
                if (authored < 0) authored = ~authored;
                if (authored < breaks.Length && breaks[authored] <= candidateStart + source.Height + 0.0001D) return;
                double remaining = pageStart + pageHeight - (candidateContent + shift);
                if (remaining <= 0.0001D) return;
                HtmlRenderBoxStyle style = _layoutStyles[candidate];
                bool fills = style.ColumnFill == "auto" && !ResolveDeclaredColumnContentHeight(style).HasValue;
                if (!fills && !_columnPageBreakRegions.Contains(candidate) && source.PagedPaintExtent <= remaining + ContentTop(candidate) + 0.0001D) {
                    // It ends on this page and keeps its layout.
                    end = candidateStart + source.Height;
                    continue;
                }
                // A region that has to start on another page is left to pagination.
                if (FindFragmentEnd(source, 0D, remaining + ContentTop(candidate), fullPageHeight: pageHeight) <= ContentTop(candidate) + 0.0001D) return;
                start = candidateStart;
                contentStart = candidateContent;
                next = new ColumnPaginationAttempt(candidate, page, geometry, pageHeight, current.PageName,
                    new PagedFloatBoundary(remaining, pageHeight, remaining - pageHeight), source.UnfragmentedHeight ?? source.Height);
            }
            current = next;
        }

        double ContentTop(IElement region) => _layoutStyles.TryGetValue(region, out HtmlRenderBoxStyle? style)
            ? style.MarginTop + style.BorderTopWidth + style.PaddingTop : 0D;
    }

    private bool TryLayoutPlannedColumns(ColumnPaginationAttempt attempt, out HtmlRenderFlowBlock result) {
        result = null!;
        if (!_columnRegionInputs.TryGetValue(attempt.Element, out var input)) return false;
        ColumnPaginationAttempt? outer = _columnPaginationAttempt;
        _columnPaginationAttempt = attempt;
        HtmlRenderFlowBlock source = _pagedColumnRegions[attempt.Element];
        try {
            return TryLayoutMultiColumnContainer(attempt.Element, input.Width, input.Style.Clone(), input.Depth, out result) && attempt.Context != null;
        } finally {
            _columnPaginationAttempt = outer;
            _pagedColumnRegions[attempt.Element] = source;
        }
    }

    /// <summary>Whether a box is followed only by what comes after it, and moves that down as it grows.</summary>
    private bool StandsInBlockFlow(IElement element, IElement owner) {
        for (IElement? box = element; box != null; box = box.ParentElement) {
            if (!_layoutStyles.TryGetValue(box, out HtmlRenderBoxStyle? style) || style.FloatSide != "none" || style.Position is "absolute" or "fixed"
                || !ReferenceEquals(box, element) && (style.Display is not ("block" or "flow-root" or "list-item") || style.ExplicitHeight.HasValue || style.MaxHeight.HasValue)) return false;
            if (ReferenceEquals(box, owner)) return true;
        }
        return false;
    }
}
