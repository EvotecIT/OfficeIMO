namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>Adds the break records of one child to those of its parent, at the end of the flow so far.</summary>
    private void AppendChildFlow(ChildFlowFacts flow, IReadOnlyList<HtmlRenderFlowBlock> children, int childIndex,
        IReadOnlyList<object> childBoundaries) {
        HtmlRenderFlowBlock child = children[childIndex];
        double childStart = flow.Height;
        if (childIndex > 0 && !string.Equals(children[childIndex - 1].PageName, child.PageName, StringComparison.Ordinal)) {
            flow.ForcedBreaks.Add(new HtmlRenderForcedBreak(childStart, HtmlPageBreakTarget.Page, child.PageName,
                changesPageName: true, boundary: childBoundaries[childIndex]));
        }
        AppendChildForcedBreaks(children, childIndex, childStart, flow.ForcedBreaks, childBoundaries);
        if (child.HasCollapsibleMargins && child.CollapsibleMarginBottom > 0.0001D
            && child.Height > child.CollapsibleMarginBottom + 0.0001D && child.OwnerElement != null) {
            // A break after the child's last painted line may leave only
            // its trailing margin to carry onto the next page.
            flow.InlineBreakProgress.Add(new HtmlInlineBreakProgress(
                childStart + child.Height - child.CollapsibleMarginBottom,
                0,
                child.OwnerElement,
                pageStartDiscardableMargin: child.CollapsibleMarginBottom,
                isBlockExit: true));
        }
        if (childIndex > 0 && child.OwnerElement != null) {
            flow.InlineBreakProgress.Add(new HtmlInlineBreakProgress(
                childStart,
                0,
                child.OwnerElement,
                isBlockEntry: true,
                pageStartDiscardableMargin: child.HasCollapsibleMargins
                    ? Math.Max(0D, child.CollapsibleMarginTop - child.LeadingFlowAdjustment)
                    : 0D));
        }
        AppendKeepWithNextRange(children, childIndex, childStart, flow.AvoidBreakRanges);

        flow.Height += child.NormalFlowAdvance;
        if (child.AvoidBreakInsideScope != HtmlFragmentationScope.None)
            flow.AvoidBreakRanges.Add(new HtmlRenderAvoidBreakRange(
                childStart + child.PagedSourceEntryGap, flow.Height, Scope: child.AvoidBreakInsideScope));
        flow.AvoidBreakRanges.AddRange(child.AvoidBreakRanges.Project(range => range.Translate(childStart)));
        flow.SafeBreakRanges.AddRange(child.SafeBreakRanges.Project(range => range.Translate(childStart)));
        foreach (double offset in child.BreakOffsets) {
            // A child's zero offset is its entry, not a break inside it. The
            // preceding sibling already contributes that boundary; forwarding
            // zero through a bordered parent can strand its top edge on the
            // previous page before any child content fits.
            // An anonymous float chunk can have a painted tail beyond its
            // normal-flow height. Keep its internal opportunities, while
            // the float context owns its final boundary and deferral.
            bool isAnonymousFloatTail = child.OwnerElement == null
                && child.PagedPaintExtent > child.Height + 0.0001D
                && offset >= child.PagedPaintExtent - 0.0001D;
            if (offset > 0.0001D && !isAnonymousFloatTail) flow.BreakOffsets.Add(childStart + offset);
        }

        foreach (HtmlRenderLineBreakGroup group in child.LineBreakGroups) {
            flow.LineBreakGroups.Add(group.Translate(childStart));
        }

        foreach (HtmlRenderContinuationGroup group in child.ContinuationGroups) {
            flow.ContinuationGroups.Add(group.Translate(0D, childStart));
        }

        foreach (HtmlRenderTrailingGroup group in child.TrailingGroups) {
            flow.TrailingGroups.Add(group.Translate(0D, childStart));
        }
        foreach (HtmlCssRunningStringAssignment assignment in child.RunningStringAssignments) {
            flow.RunningStringAssignments.Add(assignment.Translate(childStart));
        }
        foreach (HtmlInlineBreakProgress progress in child.InlineBreakProgress) {
            flow.InlineBreakProgress.Add(new HtmlInlineBreakProgress(
                childStart + progress.Offset,
                progress.LogicalCharacters,
                progress.OwnerElement,
                progress.IsBlockEntry,
                progress.PageStartDiscardableMargin,
                progress.IsBlockExit, progress.IsFlexGap));
        }

        flow.BreakOffsets.Add(flow.Height);
    }

    /// <summary>The unfragmented content of an ordinary box, as the fragment planner reads it.</summary>
    private HtmlRenderFlowBlock CreateOrdinarySource(ChildFlowFacts flow, IReadOnlyCollection<HtmlRenderVisual> visuals, double width,
        HtmlRenderBoxStyle style, string description, double extent, IReadOnlyCollection<double>? lineBreakOffsets = null,
        IEnumerable<HtmlInlineBreakProgress>? lineProgress = null) {
        ChargeLayoutOperations(1L + visuals.Count + flow.BreakOffsets.Count + (lineBreakOffsets?.Count ?? 0)
            + flow.LineBreakGroups.Count + flow.ContinuationGroups.Count + flow.TrailingGroups.Count
            + flow.RunningStringAssignments.Count + flow.InlineBreakProgress.Count + flow.ForcedBreaks.Count
            + flow.AvoidBreakRanges.Count + flow.SafeBreakRanges.Count,
            "ordinary source projection metadata");
        return new HtmlRenderFlowBlock(width, Math.Max(0D, flow.Height), visuals,
            HtmlPageBreakTarget.None, HtmlPageBreakTarget.None, style.AvoidBreakInside,
            description, flow.BreakOffsets, lineBreakOffsets,
            style.Orphans, style.Widows, flow.LineBreakGroups, flow.ContinuationGroups, flow.TrailingGroups,
            unclampedHeight: flow.Height, runningStringAssignments: flow.RunningStringAssignments,
            inlineBreakProgress: lineProgress ?? flow.InlineBreakProgress,
            forcedBreaks: flow.ForcedBreaks, avoidBreakRanges: flow.AvoidBreakRanges,
            pagedPaintExtent: extent, safeBreakRanges: flow.SafeBreakRanges);
    }

    /// <summary>The height and the break records that the children of a box contribute to it.</summary>
    private sealed class ChildFlowFacts {
        internal double Height { get; set; }
        internal List<double> BreakOffsets { get; } = new();
        internal List<HtmlRenderBreakRange> SafeBreakRanges { get; } = new();
        internal List<HtmlRenderAvoidBreakRange> AvoidBreakRanges { get; } = new();
        internal List<HtmlRenderForcedBreak> ForcedBreaks { get; } = new();
        internal List<HtmlRenderLineBreakGroup> LineBreakGroups { get; } = new();
        internal List<HtmlRenderContinuationGroup> ContinuationGroups { get; } = new();
        internal List<HtmlRenderTrailingGroup> TrailingGroups { get; } = new();
        internal List<HtmlCssRunningStringAssignment> RunningStringAssignments { get; } = new();
        internal List<HtmlInlineBreakProgress> InlineBreakProgress { get; } = new();
    }
}
