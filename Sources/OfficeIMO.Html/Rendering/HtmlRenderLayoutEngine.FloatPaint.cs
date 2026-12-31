namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Block backgrounds paint below floats and in-flow content. Outlines paint
    // after normal-flow siblings, within the same existing stacking boundaries.
    private static readonly HtmlRenderPaintPhase[] FlowPaintPhases = {
        HtmlRenderPaintPhase.BlockBackground, HtmlRenderPaintPhase.Float, HtmlRenderPaintPhase.Content, HtmlRenderPaintPhase.Outline
    };

    private static IEnumerable<HtmlRenderVisual> OrderFloatPaint(IReadOnlyList<HtmlRenderVisual> visuals) {
        if (!HtmlRenderVisualLists.Any(visuals, ContainsDeferredFlowPaint)) return visuals;
        var result = new List<HtmlRenderVisual>();
        var normal = new List<HtmlRenderVisual>();
        var projectionIdentities = new Dictionary<HtmlRenderVisual, object>();
        void FlushNormal() {
            int phases = 0;
            foreach (HtmlRenderVisual visual in normal) phases |= CollectFlowPaintPhases(visual);
            foreach (HtmlRenderPaintPhase phase in FlowPaintPhases) {
                // A large table seldom floats or outlines anything; do not walk every cell to find that out.
                if ((phases & 1 << (int)phase) == 0) continue;
                foreach (HtmlRenderVisual visual in normal) {
                    HtmlRenderVisual? fragment = FilterFlowPaint(visual, phase, projectionIdentities);
                    if (fragment != null) result.Add(fragment.WithPaintOrder(result.Count, owned: !ReferenceEquals(fragment, visual)));
                }
            }
            normal.Clear();
        }
        for (int index = 0; index < visuals.Count; index++) {
            HtmlRenderVisual visual = visuals[index];
            // Existing positioned layers retain their order relative to normal
            // phases. A descendant context also keeps its enclosing clip intact.
            if (HasNestedStackingContext(visual) || ContainsPositionedFlowPaint(visual)) {
                FlushNormal();
                result.Add(visual.WithPaintOrder(result.Count, owned: false));
            } else {
                normal.Add(visual);
            }
        }
        FlushNormal();
        return result;
    }

    // Semantic, clip and effect envelopes can contain only positioned paint.
    // Wrapping that paint does not make it a normal-flow content carrier.
    private static bool ContainsInFlowPaint(HtmlRenderVisual visual) =>
        !visual.IsOutOfFlowPaint && (visual.InvariantPaintChildren is not { Count: > 0 } children
            || HtmlRenderVisualLists.Any(children, ContainsInFlowPaint));

    // Local positioned layers already belong to their host's ordered bands.
    // Transparent envelopes retain those bands; independent boxes keep their
    // positioned descendants inside their own atomic or float paint phase.
    private static bool ContainsPositionedFlowPaint(HtmlRenderVisual visual) =>
        visual.IsOutOfFlowPaint
        || visual.PaintPhase == HtmlRenderPaintPhase.Content
            && HtmlRenderVisualLists.Any(GetFlowPaintChildren(visual, invariantOnly: true), ContainsPositionedFlowPaint);

    // Collapsed grid strokes are content-phase paint emitted after their cells, so they
    // already follow cell backgrounds without a phase split. A table whose only paint is
    // content keeps its existing order and needs no filtered copy of every row and cell.
    private static bool ContainsDeferredFlowPaint(HtmlRenderVisual visual) =>
        visual.PaintPhase is HtmlRenderPaintPhase.BlockBackground or HtmlRenderPaintPhase.Float or HtmlRenderPaintPhase.Outline
        || visual.PaintPhase == HtmlRenderPaintPhase.Content && visual.StackingContext == null
            && HtmlRenderVisualLists.Any(GetFlowPaintChildren(visual, invariantOnly: true), ContainsDeferredFlowPaint);

    private static IReadOnlyList<HtmlRenderVisual>? GetFlowPaintChildren(HtmlRenderVisual visual, bool invariantOnly = false) {
        IReadOnlyList<HtmlRenderVisual>? children = visual is HtmlRenderEffectGroup ? null
            : invariantOnly && visual is HtmlRenderSemanticGroup semantic ? semantic.InvariantVisuals
            : GetGroupChildren(visual);
        // Empty groups can own logical text or paint-neutral pagination anchors.
        // Keep them as one content leaf rather than filtering away every phase.
        return children is { Count: > 0 } ? children : null;
    }

    /// <summary>The phases for which <see cref="FilterFlowPaint"/> returns paint, as bits.</summary>
    private static int CollectFlowPaintPhases(HtmlRenderVisual visual) {
        if (visual.StackingContext == null && visual.PaintPhase == HtmlRenderPaintPhase.Content
            && GetFlowPaintChildren(visual, invariantOnly: true) is { } children) {
            int phases = 0;
            for (int index = 0; index < children.Count; index++) phases |= CollectFlowPaintPhases(children[index]);
            return phases;
        }
        return 1 << (int)(visual.PaintPhase == HtmlRenderPaintPhase.Atomic ? HtmlRenderPaintPhase.Content : visual.PaintPhase);
    }

    private static HtmlRenderVisual? FilterFlowPaint(
        HtmlRenderVisual visual, HtmlRenderPaintPhase phase,
        IDictionary<HtmlRenderVisual, object> projectionIdentities) {
        // Effects, positioned contexts, floats and independent formatting boxes
        // own their descendants' order and remain atomic in the parent phases.
        if (visual is HtmlRenderSemanticGroup { HoldsPackedVisuals: true } packed) return FilterPackedFlowPaint(packed, phase, projectionIdentities);
        IReadOnlyList<HtmlRenderVisual>? groupChildren = visual.StackingContext == null
            && visual.PaintPhase == HtmlRenderPaintPhase.Content ? GetFlowPaintChildren(visual, invariantOnly: true) : null;
        if (groupChildren != null) {
            // Phases do not change under translation, so a pending move is filtered in source
            // coordinates and carried by the fragment instead of copying every child here.
            HtmlRenderSemanticGroup? pendingGroup = null;
            HtmlRenderOffset[]? pendingOffsets = null;
            if (visual is HtmlRenderSemanticGroup semantic) {
                if (semantic.TryGetPendingTranslation(out IReadOnlyList<HtmlRenderVisual> source, out HtmlRenderOffset[] offsets)) {
                    pendingGroup = semantic;
                    pendingOffsets = offsets;
                    groupChildren = source;
                } else {
                    groupChildren = semantic.Visuals;
                }
            }
            List<HtmlRenderVisual>? filtered = null;
            for (int index = 0; index < groupChildren.Count; index++) {
                HtmlRenderVisual? child = FilterFlowPaint(groupChildren[index], phase, projectionIdentities);
                if (child == null) continue;
                filtered ??= new List<HtmlRenderVisual>(groupChildren.Count);
                // Number children as the caller's renumbering copy would, so the fragment needs none.
                // Pending children are numbered by position when the fragment is read.
                filtered.Add(pendingOffsets != null ? child
                    : child.WithPaintOrder(filtered.Count, owned: !ReferenceEquals(child, groupChildren[index])));
            }
            if (filtered == null) return null;
            IReadOnlyList<HtmlRenderVisual> fragmentChildren = filtered;
            if (visual is HtmlRenderSemanticGroup && filtered.Count == groupChildren.Count) {
                bool unchanged = true;
                for (int index = 0; index < filtered.Count; index++) {
                    if (ReferenceEquals(filtered[index], groupChildren[index])) continue;
                    unchanged = false;
                    break;
                }
                // Nothing was split off, so the group is its own only fragment, shared like any unsplit leaf.
                if (unchanged && phase == HtmlRenderPaintPhase.Content) return visual;
                if (unchanged && pendingGroup == null) fragmentChildren = groupChildren;
            }
            // Changed children remain private working lists; unchanged semantic children retain their snapshot.
            HtmlRenderVisual fragment = pendingGroup != null
                ? visual.CopyStackingContextTo(pendingGroup.WithPendingChildren(filtered, pendingOffsets!))
                : visual is HtmlRenderLogicalTextGroup text
                ? visual.CopyStackingContextTo(text.ProjectPaint(filtered, 0D, 0D, visual.PaintOrder,
                    ownsLogicalText: phase == HtmlRenderPaintPhase.Content))
                : CloneGroupWithChildren(visual, fragmentChildren);
            if (!projectionIdentities.TryGetValue(visual, out object? identity)) {
                identity = visual.PaintProjectionIdentity ?? new object();
                projectionIdentities.Add(visual, identity);
            }
            fragment.IdentifyPaintProjection(identity);
            fragment.PaintPhase = phase;
            return fragment;
        }
        HtmlRenderPaintPhase effective = visual.PaintPhase == HtmlRenderPaintPhase.Atomic
            ? HtmlRenderPaintPhase.Content : visual.PaintPhase;
        return effective == phase ? visual : null;
    }

    /// <summary>
    /// The paint of one phase of a packed row. All phases are split off on the first request, because the fragments
    /// of one cell share an identity and a packed row builds other cells on every read.
    /// </summary>
    private static HtmlRenderVisual? FilterPackedFlowPaint(HtmlRenderSemanticGroup row, HtmlRenderPaintPhase phase,
        IDictionary<HtmlRenderVisual, object> projectionIdentities) {
        if (!projectionIdentities.TryGetValue(row, out object? split)) {
            HtmlRenderSemanticGroup unpacked = row.Unpack(out HtmlRenderPackedVisuals.Writer writer);
            var identities = new Dictionary<HtmlRenderVisual, object>();
            var fragments = new HtmlRenderVisual?[FlowPaintPhases.Length];
            for (int index = 0; index < fragments.Length; index++) {
                HtmlRenderVisual? fragment = FilterFlowPaint(unpacked, FlowPaintPhases[index], identities);
                fragments[index] = ReferenceEquals(fragment, unpacked) ? row
                    : fragment is HtmlRenderSemanticGroup group ? group.Pack(writer) : fragment;
            }
            projectionIdentities.Add(row, split = fragments);
        }
        return ((HtmlRenderVisual?[])split)[Array.IndexOf(FlowPaintPhases, phase)];
    }

    /// <summary>Orders a box before an atomic formatting or effect envelope hides its phases.</summary>
    private static HtmlRenderFlowBlock OrderBoxFlowPaint(HtmlRenderFlowBlock block) {
        IEnumerable<HtmlRenderVisual> ordered = OrderFloatPaint(block.Visuals);
        bool changed = !ReferenceEquals(ordered, block.Visuals);
        if (block.ContinuationGroups.Count == 0 && block.TrailingGroups.Count == 0) {
            return changed ? block.WithVisuals(ordered) : block;
        }
        HtmlRenderContinuationGroup[] continuations = block.ContinuationGroups.Select(group => {
            IEnumerable<HtmlRenderVisual> groupPaint = OrderFloatPaint(group.Visuals);
            if (ReferenceEquals(groupPaint, group.Visuals)) return group;
            changed = true;
            return new HtmlRenderContinuationGroup(group.StartsAfter, group.EndsAt, group.Height, groupPaint);
        }).ToArray();
        HtmlRenderTrailingGroup[] trailing = block.TrailingGroups.Select(group => {
            IEnumerable<HtmlRenderVisual> groupPaint = OrderFloatPaint(group.Visuals);
            if (ReferenceEquals(groupPaint, group.Visuals)) return group;
            changed = true;
            return new HtmlRenderTrailingGroup(group.StartsAt, group.ContentEndsAt,
                group.SourceEndsAt, group.Height, groupPaint, group.Tail);
        }).ToArray();
        return changed ? block.WithVisuals(ordered, continuationGroups: continuations, trailingGroups: trailing) : block;
    }

    /// <summary>Closes the same formatting boundary on ordinary and detached repeated fragments.</summary>
    private static void CloseBoxFlowPaint(HtmlRenderFlowBlock block) {
        if (block.ContinuationGroups.Count == 0 && block.TrailingGroups.Count == 0) {
            foreach (HtmlRenderVisual visual in block.Visuals) visual.CloseFlowPaint();
            return;
        }
        // Visual classes retain reference equality. A shared root crosses this
        // boundary once even if more than one fragment channel retains it.
        var closed = new HashSet<HtmlRenderVisual>();
        foreach (HtmlRenderVisual visual in block.Visuals
            .Concat(block.ContinuationGroups.SelectMany(group => group.Visuals))
            .Concat(block.TrailingGroups.SelectMany(group => group.Visuals))) {
            if (closed.Add(visual)) visual.CloseFlowPaint();
        }
    }

    /// <summary>Recombines the paint phases of one source block's body and repeated table groups.</summary>
    private static IEnumerable<HtmlRenderVisual> OrderRepeatedTableFragmentPaint(IReadOnlyList<HtmlRenderVisual> visuals) {
        var roots = new List<HtmlRenderVisual>(visuals.Count);
        foreach (HtmlRenderVisual visual in visuals) {
            // A block's root envelope is atomic relative to outside siblings.
            // Here all roots belong to that same block; its nested independent
            // formatting/effect/stacking contexts retain their existing order.
            if (visual.PaintPhase == HtmlRenderPaintPhase.Atomic && visual.StackingContext == null
                && visual.AtomicSourcePaintPhase is { } sourcePhase) {
                HtmlRenderVisual root = visual is HtmlRenderSemanticGroup semantic
                    && semantic.TryGetPendingTranslation(out IReadOnlyList<HtmlRenderVisual> source, out HtmlRenderOffset[] offsets)
                    && source.Count > 0
                    ? visual.CopyStackingContextTo(semantic.WithPendingChildren(source, offsets))
                    : GetFlowPaintChildren(visual) is { } children
                    ? CloneGroupWithChildren(visual, children)
                    : visual.Translate(0D, 0D, visual.PaintOrder);
                root.PaintPhase = sourcePhase;
                roots.Add(root);
            } else {
                roots.Add(visual);
            }
        }
        return OrderFloatPaint(roots);
    }

    private static List<HtmlRenderVisual> OrderPageFloatPaint(List<HtmlRenderVisual> visuals) {
        if (!HtmlRenderVisualLists.Any(visuals, ContainsDeferredFlowPaint)) return visuals;
        var normal = visuals.Where(visual => visual.PaintOrder >= 0 && visual.PaintOrder < 1000000000).OrderBy(visual => visual.PaintOrder).ToList();
        return visuals.Where(visual => visual.PaintOrder < 0).OrderBy(visual => visual.PaintOrder)
            .Concat(OrderFloatPaint(normal))
            .Concat(visuals.Where(visual => visual.PaintOrder >= 1000000000).OrderBy(visual => visual.PaintOrder)).ToList();
    }
}
