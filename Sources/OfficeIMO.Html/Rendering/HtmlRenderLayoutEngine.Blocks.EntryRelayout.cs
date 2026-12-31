using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>Retains the ordinary owner state needed if its entry keep moves already projected descendants.</summary>
    private ConstrainedEntryRelayoutState? CaptureConstrainedEntryRelayout(IElement element,
        HtmlRenderBoxStyle style, ConstrainedProjectionScope scope, PagedFloatBoundary? boundary,
        bool usesBlockFormatting) {
        ConstrainedSourceProjection? context = _constrainedSourceProjection;
        if (!scope.CanProject || !boundary.HasValue || context == null) return null;
        bool siblingKeep = usesBlockFormatting && HasConstrainedSiblingPageKeep(element);
        bool constrainedOwner = usesBlockFormatting && _constrainedOverflowElements.Contains(element);
        // A first-content snapshot alone must not rebuild later leaf entries:
        // their shared fragments still own page-start margin discard.
        bool allowsInteriorRelayout = context.TargetAncestors.Contains(element)
            || style.AvoidBreakInside && usesBlockFormatting || siblingKeep;
        if (!allowsInteriorRelayout && !constrainedOwner) return null;
        double available = boundary.Value.RemainingHeight
            - style.MarginTop - style.BorderTopWidth - style.PaddingTop;
        if (available <= 0.0001D)
            available += (Math.Floor(-available / context.PageHeight) + 1D) * context.PageHeight;
        // An authored first-child margin can defer its source even when this
        // owner's own box begins at an otherwise empty page.
        if (available >= context.PageHeight - 0.0001D && !siblingKeep) allowsInteriorRelayout = false;
        if (!allowsInteriorRelayout && !constrainedOwner) return null;
        CheckCancellation();
        ChargeLayoutOperation("constrained entry relayout state");
        return new ConstrainedEntryRelayoutState(style.Clone(), CaptureLayoutState(), context.Changed, context.NeedsProjection,
            allowsInteriorRelayout);
    }

    /// <summary>Only ordinary sibling page keeps can request an interior child-entry rebuild.</summary>
    private bool HasConstrainedSiblingPageKeep(IElement element) {
        foreach (IElement child in element.Children) {
            CheckCancellation();
            ChargeLayoutOperation("constrained sibling keep ownership");
            if (!_layoutStyles.TryGetValue(child, out HtmlRenderBoxStyle? style)) {
                // Transparent wrappers have no normal-flow placement. Their
                // semantic boundary retains the same resolved style used to
                // flatten their children, including stylesheet/inherited display.
                if (!_flattenedSemanticBoundaries.TryGetValue(child, out FlattenedSemanticBoundary? boundary)) continue;
                style = boundary.Style;
            }
            if (((style.AvoidBreakBeforeScope | style.AvoidBreakAfterScope) & HtmlFragmentationScope.Page) != 0)
                return true;
            if (style.Display == "contents" && HasConstrainedSiblingPageKeep(child)) return true;
        }
        return false;
    }

    /// <summary>
    /// Rebuilds nested ordinary sources after their ancestor moves to a fresh page.
    /// A discarded descendant gap is never reused at the ancestor's new origin.
    /// </summary>
    private bool TryRelayoutConstrainedEntry(IElement element, double containingWidth,
        HtmlRenderBoxStyle parentStyle, int depth, IElement? continuationTarget,
        int continuationLogicalCharacters, PagedFloatBoundary boundary,
        IReadOnlyList<HtmlFloatExclusion>? inheritedFloats, ICollection<HtmlFloatExclusion>? emittedFloats,
        InlineFloatContext? surroundingFloats, double gap, ConstrainedEntryRelayoutState state,
        out HtmlRenderFlowBlock reflowed) {
        reflowed = null!;
        ConstrainedSourceProjection context = _constrainedSourceProjection!;
        CheckCancellation();
        ChargeLayoutOperation("constrained fresh-entry relayout");
        // The same owner can retry only once on a recursion path: its content
        // then begins on a fresh page and the shared planner must make progress.
        if (!context.EntryRelayoutOwners.Add(element)) {
            context.FailedReason = "constrained-entry-without-fresh-page-progress";
            return false;
        }
        try {
            RestoreConstrainedEntryState(state, context);
            reflowed = LayoutElement(element, containingWidth, state.Style, parentStyle, depth,
                continuationTarget, continuationLogicalCharacters, boundary.Shift(gap), inheritedFloats,
                emittedFloats, surroundingFloats).AdjustLeadingFlowSpace(-gap);
            reflowed.PagedSourceEntryGap += gap;
            context.Changed = true;
            context.NeedsProjection = true;
            return true;
        } finally {
            context.EntryRelayoutOwners.Remove(element);
        }
    }

    private void RestoreConstrainedEntryState(ConstrainedEntryRelayoutState state,
        ConstrainedSourceProjection context) {
        CheckCancellation();
        RestoreLayoutState(state.Layout, "constrained entry state restoration");
        context.Changed = state.Changed;
        context.NeedsProjection = state.NeedsProjection;
    }

    /// <summary>Marks the current placements, styles and node order. It is valid while the projection records its changes.</summary>
    private LayoutStateCheckpoint CaptureLayoutState() => new(_normalFlowPlacements.Checkpoint, _layoutStyles.Checkpoint,
        _inlineFloatOverhangs.Checkpoint, _semanticNodeIds.Checkpoint, _nextSemanticNodeId, _nextLogicalTextOrder);

    /// <summary>Undoes the layout changes since a checkpoint and charges for each of them.</summary>
    private void RestoreLayoutState(LayoutStateCheckpoint state, string source) {
        ChargeLayoutOperations(1L + _normalFlowPlacements.Checkpoint - state.Placements + _layoutStyles.Checkpoint - state.Styles
            + _inlineFloatOverhangs.Checkpoint - state.FloatOverhangs + _semanticNodeIds.Checkpoint - state.SemanticNodes, source);
        RollBackLayoutState(state);
    }

    private void RollBackLayoutState(LayoutStateCheckpoint state) {
        _normalFlowPlacements.RollBack(state.Placements);
        _layoutStyles.RollBack(state.Styles);
        _inlineFloatOverhangs.RollBack(state.FloatOverhangs);
        _semanticNodeIds.RollBack(state.SemanticNodes);
        _nextSemanticNodeId = state.SemanticOrder;
        _nextLogicalTextOrder = state.LogicalOrder;
    }

    private void StartRecordingLayoutState() {
        _normalFlowPlacements.StartRecording();
        _layoutStyles.StartRecording();
        _inlineFloatOverhangs.StartRecording();
        _semanticNodeIds.StartRecording();
    }

    private void StopRecordingLayoutState() {
        _normalFlowPlacements.StopRecording();
        _layoutStyles.StopRecording();
        _inlineFloatOverhangs.StopRecording();
        _semanticNodeIds.StopRecording();
    }

    private readonly record struct LayoutStateCheckpoint(int Placements, int Styles, int FloatOverhangs, int SemanticNodes,
        int SemanticOrder, int LogicalOrder);

    private sealed record ConstrainedEntryRelayoutState(HtmlRenderBoxStyle Style, LayoutStateCheckpoint Layout,
        bool Changed, bool NeedsProjection, bool AllowsInteriorRelayout);
}
