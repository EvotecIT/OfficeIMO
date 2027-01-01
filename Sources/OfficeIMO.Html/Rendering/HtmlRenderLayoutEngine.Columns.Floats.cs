using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private int _columnContentDepth;
    private int _columnBreakFallbackDepth;

    private IReadOnlyList<HtmlRenderFlowBlock> BuildMultiColumnChildBlocks(
        IElement element,
        IEnumerable<INode> nodes,
        double width,
        HtmlRenderBoxStyle style,
        int depth,
        bool includeGeneratedBefore = true,
        bool includeGeneratedAfter = true,
        bool ordinaryColumnBreaks = true,
        IElement? continuationTarget = null,
        int continuationLogicalCharacters = 0) {
        bool hasFloats = ContainsFloats(element, width, style, depth);
        bool fallback = !ordinaryColumnBreaks || hasFloats;
        _columnContentDepth++;
        if (fallback) _columnBreakFallbackDepth++;
        try {
            return BuildMultiColumnChildBlocksCore(element, nodes, width, style, depth,
                includeGeneratedBefore, includeGeneratedAfter, hasFloats, continuationTarget, continuationLogicalCharacters);
        } finally {
            if (fallback) _columnBreakFallbackDepth--;
            _columnContentDepth--;
        }
    }

    private IReadOnlyList<HtmlRenderFlowBlock> BuildMultiColumnChildBlocksCore(
        IElement element, IEnumerable<INode> nodes, double width, HtmlRenderBoxStyle style, int depth,
        bool includeGeneratedBefore, bool includeGeneratedAfter, bool hasFloats, IElement? continuationTarget, int continuationLogicalCharacters) {
        if (!hasFloats) {
            IReadOnlyList<HtmlRenderFlowBlock> ordinary = BuildChildBlocks(element, nodes, width, style, depth,
                includeGeneratedBefore, includeGeneratedAfter, continuationTarget, continuationLogicalCharacters);
            return HasSignedFlowAllocation(ordinary)
                ? new[] { BuildNormalFlowSurface(ordinary, width, element) } : ordinary;
        }

        // Share the ordinary float exclusions between sibling paragraphs. The
        // float does not advance normal flow, but its paint must survive slicing
        // and remain whole at a column boundary.
        var exclusions = new List<HtmlFloatExclusion>();
        IReadOnlyList<HtmlRenderFlowBlock> children = BuildChildBlocks(
            element, nodes, width, style, depth, includeGeneratedBefore, includeGeneratedAfter,
            continuationTarget, continuationLogicalCharacters, emittedFloats: exclusions);
        if (exclusions.Count == 0) return HasSignedFlowAllocation(children)
            ? new[] { BuildNormalFlowSurface(children, width, element) } : children;

        RecordColumnFloatPlacements(element, exclusions);
        var visuals = new List<HtmlRenderVisual>();
        var layers = new List<FlowPaintLayer>();
        var offsets = new SortedSet<double>();
        var safeBreakRanges = new List<HtmlRenderBreakRange>();
        var lineGroups = new List<HtmlRenderLineBreakGroup>();
        var keeps = new List<HtmlRenderAvoidBreakRange>();
        var runningStrings = new List<HtmlCssRunningStringAssignment>();
        var progress = new List<HtmlInlineBreakProgress>();
        var forcedBreaks = new List<HtmlRenderForcedBreak>();
        var continuationGroups = new List<HtmlRenderContinuationGroup>();
        var trailingGroups = new List<HtmlRenderTrailingGroup>();
        double height = 0D;
        double contentEnd = 0D;
        object[] childBoundaries = CreateFlowBoundaries(children);
        for (int index = 0; index < children.Count; index++) {
            HtmlRenderFlowBlock child = children[index];
            layers.Add(new FlowPaintLayer(child, 0D, height, index));
            foreach (double offset in child.BreakOffsets) {
                // The float context owns an anonymous chunk's painted tail.
                // It is not a content cut in a neighboring paragraph.
                bool isAnonymousFloatTail = child.OwnerElement == null
                    && child.PagedPaintExtent > child.Height + 0.0001D
                    && offset >= child.PagedPaintExtent - 0.0001D;
                if (!isAnonymousFloatTail) offsets.Add(height + offset);
            }
            // A float edge can supply a candidate between text baselines.
            // It must still satisfy the paragraph's orphan and widow limits.
            lineGroups.AddRange(child.LineBreakGroups.Select(group => group.Translate(height).WithInteriorBreaks()));
            // Painted float tails can overlap the next normal-flow child. They
            // cannot carry that child's legal cuts into its content.
            safeBreakRanges.AddRange(HtmlRenderBreakRange.Normalize(child.SafeBreakRanges, child.Height)
                .Select(range => range.Translate(height)));
            AppendKeepWithNextRange(children, index, height, keeps);
            if (child.AvoidBreakInsideScope != HtmlFragmentationScope.None)
                keeps.Add(new HtmlRenderAvoidBreakRange(height, height + child.Height, Scope: child.AvoidBreakInsideScope));
            keeps.AddRange(child.AvoidBreakRanges.Select(range => range.Translate(height)));
            runningStrings.AddRange(child.RunningStringAssignments.Select(item => item.Translate(height)));
            if (index > 0 && child.OwnerElement != null) progress.Add(new HtmlInlineBreakProgress(height, 0, child.OwnerElement, isBlockEntry: true,
                pageStartDiscardableMargin: child.HasCollapsibleMargins ? Math.Max(0D, child.CollapsibleMarginTop - child.LeadingFlowAdjustment) : 0D));
            progress.AddRange(child.InlineBreakProgress.Select(item => item.Translate(height)));
            AppendChildForcedBreaks(children, index, height, forcedBreaks, childBoundaries);
            continuationGroups.AddRange(child.ContinuationGroups.Select(group => group.Translate(0D, height)));
            trailingGroups.AddRange(child.TrailingGroups.Select(group => group.Translate(0D, height)));
            height += child.NormalFlowAdvance;
            // The empty block below the text only reaches the end of the floats.
            if (child.OwnerElement != null || child.Visuals.Count > 0) contentEnd = height;
        }
        AppendFlowPaintLayers(visuals, layers);
        // Below the text, the next part of a float starts the next column.
        foreach (HtmlFloatExclusion exclusion in exclusions)
            foreach (HtmlRenderBreakRange gap in exclusion.Gaps ?? Array.Empty<HtmlRenderBreakRange>())
                if (exclusion.Y + gap.End >= contentEnd - 0.0001D) offsets.Add(exclusion.Y + gap.End);
        height = Math.Max(height, exclusions.Max(item => item.Bottom));
        RemoveColumnBreaksInsideFloats(offsets, exclusions);
        // The rest of a float would be lost where only the text beside it starts again.
        IReadOnlyList<(double Start, double End)> floats = MergeFloatIntervals(exclusions.Select(item => new HtmlRenderBreakRange(item.Y, item.Bottom)));
        int passed = 0;
        progress = progress.OrderBy(item => item.Offset).Where(item => !IsInsideFloat(floats, item.Offset, ref passed)).ToList();
        return new[] { new HtmlRenderFlowBlock(
            width, height, visuals, HtmlPageBreakTarget.None, HtmlPageBreakTarget.None,
            false, HtmlRenderStyleResolver.DescribeSource(element), offsets,
            lineBreakGroups: lineGroups, continuationGroups: continuationGroups,
            trailingGroups: trailingGroups, runningStringAssignments: runningStrings,
            inlineBreakProgress: progress, forcedBreaks: forcedBreaks, avoidBreakRanges: keeps,
            safeBreakRanges: HtmlRenderBreakRange.Exclude(safeBreakRanges,
                exclusions.SelectMany(item => item.ContentRanges()))) };
    }

    private void RemoveColumnBreaksInsideFloats(SortedSet<double> offsets, IReadOnlyList<HtmlFloatExclusion> exclusions) {
        // A float edge is not itself a legal text break. Filter the existing
        // content cuts with a merged interval sweep instead of scanning every
        // historical float for each cut.
        IReadOnlyList<(double Start, double End)> intervals = MergeFloatIntervals(exclusions.SelectMany(item => item.ContentRanges()));
        int interval = 0;
        foreach (double offset in offsets.ToArray()) if (IsInsideFloat(intervals, offset, ref interval)) offsets.Remove(offset);
    }

    /// <summary>Joins overlapping floats. Floats that only touch stay apart, as content can be divided between them.</summary>
    private IReadOnlyList<(double Start, double End)> MergeFloatIntervals(IEnumerable<HtmlRenderBreakRange> floats) {
        var intervals = new List<(double Start, double End)>();
        foreach (HtmlRenderBreakRange range in floats.OrderBy(item => item.Start)) {
            CheckCancellation();
            ChargeLayoutOperation("column float interval");
            if (intervals.Count > 0 && range.Start < intervals[intervals.Count - 1].End - 0.0001D) {
                var previous = intervals[intervals.Count - 1];
                intervals[intervals.Count - 1] = (previous.Start, Math.Max(previous.End, range.End));
            } else {
                intervals.Add((range.Start, range.End));
            }
        }
        return intervals;
    }

    /// <summary>Whether an offset lies between the edges of a float. The offsets have to come in ascending order.</summary>
    private bool IsInsideFloat(IReadOnlyList<(double Start, double End)> intervals, double offset, ref int interval) {
        CheckCancellation();
        ChargeLayoutOperation("column float break filtering");
        while (interval < intervals.Count && intervals[interval].End <= offset + 0.0001D) interval++;
        return interval < intervals.Count && offset > intervals[interval].Start + 0.0001D && offset < intervals[interval].End - 0.0001D;
    }
}
