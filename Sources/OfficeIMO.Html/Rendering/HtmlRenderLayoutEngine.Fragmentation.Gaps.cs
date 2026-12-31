namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>Space that a page break leaves in a source.</summary>
    /// <param name="Cut">The source offset where the page ends.</param>
    /// <param name="Gap">The space inserted there.</param>
    /// <param name="FlowAdvance">The part of the gap that also moves the following flow.</param>
    /// <param name="BackgroundWindow">How far the backgrounds of the ending page are painted.</param>
    /// <param name="ForcedBoundary">The authored break that ends the page.</param>
    /// <param name="InitialEmptyRun">Whether only empty content precedes the cut.</param>
    private readonly record struct PagedSourceGap(double Cut, double Gap, double FlowAdvance,
        PagedBackgroundWindow? BackgroundWindow = null, object? ForcedBoundary = null, bool InitialEmptyRun = false);

    /// <summary>
    /// Inserts the gaps of all pages in one pass, without changing unrelated paint or source owners. The cuts are
    /// offsets in the unchanged source, in ascending order, and may coincide.
    /// </summary>
    /// <param name="block">The source.</param>
    /// <param name="gaps">The gaps.</param>
    /// <param name="absorbInStretchTail">Takes the gap from the unused end of a stretched box instead of making it taller.</param>
    /// <param name="realizedBoundaries">Authored breaks that already end a full page, with the number of gaps inserted before each.</param>
    private HtmlRenderFlowBlock InsertPagedSourceGaps(HtmlRenderFlowBlock block, IReadOnlyList<PagedSourceGap> gaps,
        bool absorbInStretchTail, IReadOnlyDictionary<object, int>? realizedBoundaries = null) {
        CheckCancellation();
        ChargeLayoutOperations(1L + gaps.Count + block.Visuals.Count + block.BreakOffsets.Count
            + block.SafeBreakRanges.Count + block.LineBreakGroups.Count + block.AvoidBreakRanges.Count
            + block.ContinuationGroups.Count + block.TrailingGroups.Count + block.ForcedBreaks.Count
            + block.InlineBreakProgress.Count + block.RunningStringAssignments.Count, "paged source gap mapping");
        // shifts[n] is what the first n gaps add to the offsets behind them.
        var cuts = new double[gaps.Count];
        var shifts = new double[gaps.Count + 1];
        double advance = 0D;
        for (int index = 0; index < gaps.Count; index++) {
            cuts[index] = gaps[index].Cut;
            shifts[index + 1] = shifts[index] + gaps[index].Gap;
            if (!absorbInStretchTail) advance += gaps[index].FlowAdvance;
        }
        double height = Math.Max(0D, block.Height + advance);
        double extent = absorbInStretchTail ? height : Math.Max(height, block.PagedPaintExtent + shifts[gaps.Count]);
        IReadOnlyList<HtmlRenderVisual> visuals = gaps.Count == 0 ? block.Visuals : MoveVisuals();
        if (absorbInStretchTail) visuals = SliceVisuals(visuals, 0D, height, includeEndAnchor: true);

        return new HtmlRenderFlowBlock(
            block.Width,
            height,
            visuals,
            block.BreakBefore,
            block.BreakAfter,
            block.AvoidBreakInside,
            block.Source,
            block.BreakOffsets.Select(Shift)
                .Concat(cuts.Select((cut, index) => cut + shifts[index]))
                .Concat(cuts.Select((cut, index) => cut + shifts[index + 1])),
            lineBreakGroups: block.LineBreakGroups.Project(group => new HtmlRenderLineBreakGroup(
                group.Offsets.Select(Shift),
                group.Orphans,
                group.Widows,
                group.HasImplicitFinalLine,
                Shift(group.Start),
                ShiftEnd(group.End),
                group.CheckInteriorBreaks,
                group.FinalLineMarginBreak)),
            continuationGroups: block.ContinuationGroups.Project(group => new HtmlRenderContinuationGroup(
                Shift(group.StartsAfter), Shift(group.EndsAt), group.Height, group.Visuals)),
            trailingGroups: block.TrailingGroups.Project(group => new HtmlRenderTrailingGroup(
                Shift(group.StartsAt), Shift(group.ContentEndsAt), Shift(group.SourceEndsAt), group.Height, group.Visuals, group.Tail)),
            forcedBreaks: block.ForcedBreaks.Project(MapForcedBreak),
            pageName: block.PageName,
            stackingZIndex: block.StackingZIndex,
            stackingSourceOrder: block.StackingSourceOrder,
            hasCollapsibleMargins: block.HasCollapsibleMargins,
            collapsibleMarginTop: block.CollapsibleMarginTop,
            collapsibleMarginBottom: block.CollapsibleMarginBottom,
            ownerElement: block.OwnerElement,
            collapsesThrough: block.CollapsesThrough,
            unclampedHeight: block.UnclampedHeight + advance,
            runningStringAssignments: block.RunningStringAssignments.Project(assignment =>
                assignment.Translate(Shift(assignment.Offset) - assignment.Offset)),
            inlineBreakProgress: block.InlineBreakProgress.Project(progress => new HtmlInlineBreakProgress(
                Shift(progress.Offset), progress.LogicalCharacters, progress.OwnerElement,
                progress.IsBlockEntry, progress.PageStartDiscardableMargin, progress.IsBlockExit, progress.IsFlexGap)),
            inlineContinuationStart: block.InlineContinuationStart,
            supportsInlineContinuationReflow: block.SupportsInlineContinuationReflow,
            layoutViewportWidth: block.LayoutViewportWidth,
            layoutViewportHeight: block.LayoutViewportHeight,
            leadingFlowAdjustment: block.LeadingFlowAdjustment,
            collapsibleMarginTopGroup: block.CollapsibleMarginTopGroup,
            collapsibleMarginBottomGroup: block.CollapsibleMarginBottomGroup,
            avoidBreakRanges: block.AvoidBreakRanges.Project(range => new HtmlRenderAvoidBreakRange(
                Shift(range.Start), ShiftEnd(range.End), range.Soft, range.Scope)),
            pagedPaintExtent: extent,
            safeBreakRanges: MapSafeBreakRanges()) {
                AvoidBreakInsideScope = block.AvoidBreakInsideScope,
                RetainsZeroHeightFlowCarrier = block.RetainsZeroHeightFlowCarrier,
                KnownNoInFlowLineBoxes = block.KnownNoInFlowLineBoxes,
                HasZeroHeightOrdinaryContent = block.HasZeroHeightOrdinaryContent,
                PagedSourceEntryGap = block.PagedSourceEntryGap,
                SourceEntryNode = block.SourceEntryNode,
                UnfragmentedHeight = block.UnfragmentedHeight,
                ColumnOverflowContent = block.ColumnOverflowContent == null ? null
                    : InsertPagedSourceGaps(block.ColumnOverflowContent, gaps, absorbInStretchTail, realizedBoundaries)
            };

        // Content at a cut starts the next page, while a range that ends there stays on its own.
        double Shift(double offset) => offset + shifts[UpperBound(cuts, offset + 0.0001D)];
        double ShiftEnd(double offset) => offset + shifts[LowerBound(cuts, offset - 0.0001D)];

        List<HtmlRenderVisual> MoveVisuals() {
            var moved = new List<HtmlRenderVisual>(block.Visuals.Count);
            double start = 0D;
            for (int page = 0; page <= gaps.Count; page++) {
                bool last = page == gaps.Count;
                double end = last ? block.PagedPaintExtent : cuts[page];
                if (page > 0 && !last && end <= start) continue;
                IReadOnlyList<HtmlRenderVisual> source = SliceCandidates(block, start, end);
                ChargeLayoutOperations(source.Count, "paged source gap mapping");
                double offset = start + shifts[page];
                foreach (HtmlRenderVisual visual in SliceVisuals(source, start, end, includeEndAnchor: last,
                    backgroundWindow: last ? null : gaps[page].BackgroundWindow)) {
                    moved.Add(page == 0 ? visual : visual.Translate(0D, offset, moved.Count));
                }
                start = end;
            }
            return moved;
        }

        HtmlRenderForcedBreak MapForcedBreak(HtmlRenderForcedBreak item) {
            double offset = item.Offset;
            int next = LowerBound(cuts, offset - 0.0001D);
            int realizedAt = realizedBoundaries != null && realizedBoundaries.TryGetValue(item.Boundary, out int count) ? count : -1;
            item = item.Translate(shifts[next]);
            for (; next < cuts.Length && cuts[next] <= offset + 0.0001D; next++) {
                if (realizedAt >= 0 && realizedAt <= next) {
                    item = item.ProjectAt(item.Offset);
                    realizedAt = -1;
                }
                double cut = cuts[next] + shifts[next];
                PagedSourceGap gap = gaps[next];
                if (gap.ForcedBoundary != null && Math.Abs(item.Offset - cut) <= 0.0001D) {
                    if (gap.InitialEmptyRun) {
                        // The owner's real leading control was already applied.
                        // Coincident empty interior boundaries form one initial move.
                        if (item.Edge == HtmlRenderBreakEdge.Leading) continue;
                        if (item.Target == HtmlPageBreakTarget.Page && !item.ChangesPageName) {
                            item = item.ProjectAt(item.Offset + gap.Gap, forceFollowingFlow: item.IsAfter);
                            continue;
                        }
                    }
                    // A prior empty boundary already owns the preceding page edge.
                    // Later distinct boundaries at this offset still move with their source.
                    if (item.Projected) continue;
                    if (ReferenceEquals(item.Boundary, gap.ForcedBoundary)) {
                        item = item.ProjectAt(item.Offset + gap.Gap);
                        continue;
                    }
                }
                if (item.Offset >= cut - 0.0001D) item = item.Translate(gap.Gap);
            }
            return realizedAt >= 0 ? item.ProjectAt(item.Offset) : item;
        }

        // Maps each side of a cut independently; inserted spacing is not a source interval unless backgrounds fill it.
        IReadOnlyList<HtmlRenderBreakRange> MapSafeBreakRanges() {
            var result = new List<HtmlRenderBreakRange>(block.SafeBreakRanges.Count + gaps.Count);
            for (int index = 0; index < cuts.Length; index++) {
                if (gaps[index].BackgroundWindow.HasValue)
                    result.Add(new HtmlRenderBreakRange(cuts[index] + shifts[index], cuts[index] + shifts[index + 1]));
            }
            foreach (HtmlRenderBreakRange range in block.SafeBreakRanges) {
                CheckCancellation();
                int first = LowerBound(cuts, range.Start);
                int last = UpperBound(cuts, range.End);
                ChargeLayoutOperations(1L + last - first, "paged source break interval gap mapping");
                for (int index = first; index <= last; index++) {
                    double start = index == first ? range.Start : cuts[index - 1];
                    double end = index == last ? range.End : cuts[index];
                    result.Add(new HtmlRenderBreakRange(start + shifts[index], end + shifts[index]));
                }
            }
            return HtmlRenderBreakRange.Normalize(result, extent);
        }
    }

    private static int LowerBound(double[] values, double target) {
        int low = 0;
        int high = values.Length;
        while (low < high) {
            int middle = low + ((high - low) >> 1);
            if (values[middle] < target) low = middle + 1;
            else high = middle;
        }
        return low;
    }
}
