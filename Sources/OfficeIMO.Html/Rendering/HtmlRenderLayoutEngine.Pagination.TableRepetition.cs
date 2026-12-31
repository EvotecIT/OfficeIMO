namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // The tables of a block whose repeated groups are painted inside the opacity, transforms and clips around the table.
    private readonly Dictionary<HtmlRenderFlowBlock, ISet<string>> _tablesRepeatedInsideEffects = new();
    private RepeatedTableGroupPlacement? _repeatedGroupPlacement;

    private HtmlRenderFlowBlock QualifySharedTableRepetition(HtmlRenderFlowBlock block) {
        if (block.ContinuationGroups.Count == 0 && block.TrailingGroups.Count == 0) return block;
        var effectOwners = new HashSet<string>(StringComparer.Ordinal);
        var movedOwners = new HashSet<string>(StringComparer.Ordinal);
        CollectEffectTableOwners(block.Visuals, false, false, new List<HtmlRenderClipGroup>(), effectOwners, movedOwners);
        var tablePaintEnds = new Dictionary<string, double>(StringComparer.Ordinal);
        double DiagnosticEnd(string? owner, double sourceEnd) {
            if (owner == null) return sourceEnd;
            if (!tablePaintEnds.TryGetValue(owner, out double paintEnd)) {
                paintEnd = sourceEnd;
                foreach (HtmlRenderVisual visual in EnumeratePageFloatVisuals(block.Visuals)) {
                    ChargeLayoutOperation("table repetition painted extent");
                    if (visual is HtmlRenderSemanticGroup table && IsTableFormattingGroup(table)
                        && table.StructureElementKey == owner) {
                        paintEnd = LastAtomicParallelVisualBottom(new[] { table }, includePaintAndMetadata: true);
                        break;
                    }
                }
                tablePaintEnds.Add(owner, paintEnd);
            }
            // A wrapper's unpainted trailing margin needs no repeated group.
            return Math.Min(sourceEnd, paintEnd);
        }
        var headers = block.ContinuationGroups.Select(group =>
            (Group: group, Table: RepeatedTable(group.Visuals))).ToArray();
        var owners = headers.Select(header => (Owner: header.Table?.StructureElementKey, Start: header.Group.StartsAfter, End: header.Group.EndsAt))
            .Concat(block.TrailingGroups.Select(group =>
                (Owner: RepeatedTable(group.Visuals)?.StructureElementKey, Start: group.StartsAt, End: group.SourceEndsAt))).ToArray();
        var suppressed = new List<SuppressedTableRepeat>();
        var continuations = new List<HtmlRenderContinuationGroup>();
        foreach (var header in headers) {
            bool hasEffect = header.Table?.StructureElementKey is { } headerOwner && movedOwners.Contains(headerOwner);
            bool parallel = false;
            foreach (var other in owners) {
                ChargeLayoutOperation("parallel table header ownership");
                if (header.Table?.StructureElementKey != other.Owner
                    && header.Group.StartsAfter < other.End - 0.0001D
                    && other.Start < header.Group.EndsAt - 0.0001D) {
                    parallel = true;
                    break;
                }
            }
            if (parallel || hasEffect) suppressed.Add(new SuppressedTableRepeat(header.Table?.StructureElementKey, header.Table?.Source, true,
                header.Group.StartsAfter, DiagnosticEnd(header.Table?.StructureElementKey, header.Group.EndsAt), hasEffect));
            else continuations.Add(header.Group);
        }

        var trailing = new List<HtmlRenderTrailingGroup>();
        foreach (HtmlRenderTrailingGroup group in block.TrailingGroups) {
            HtmlRenderSemanticGroup? table = RepeatedTable(group.Visuals);
            string? owner = table?.StructureElementKey;
            bool hasEffect = owner != null && movedOwners.Contains(owner);
            // Consuming a repeated footer advances the shared source offset past
            // its original footer. That interval must contain no other content.
            // Assess the complete scene so later anonymous chunks and ordinary
            // paragraphs participate alongside other floats.
            bool parallel = owner != null && HasForeignContentInTableFooterInterval(
                block.Visuals, owner, group.ContentEndsAt, group.SourceEndsAt);
            if (parallel || hasEffect) suppressed.Add(new SuppressedTableRepeat(owner, table?.Source, false,
                group.StartsAt, DiagnosticEnd(owner, group.SourceEndsAt), hasEffect));
            else trailing.Add(group);
        }
        if (suppressed.Count == 0) {
            if (effectOwners.Count > 0) _tablesRepeatedInsideEffects[block] = effectOwners;
            return block;
        }
        HtmlRenderFlowBlock qualified = block.WithVisuals(block.Visuals, continuationGroups: continuations, trailingGroups: trailing);
        if (effectOwners.Count > 0) _tablesRepeatedInsideEffects[qualified] = effectOwners;
        _suppressedParallelTableRepeats[qualified] = suppressed;
        return qualified;
    }

    private HtmlRenderSemanticGroup? RepeatedTable(IEnumerable<HtmlRenderVisual> visuals) =>
        EnumeratePageFloatVisuals(visuals).OfType<HtmlRenderSemanticGroup>()
            .FirstOrDefault(IsTableFormattingGroup);

    /// <summary>
    /// Slices a page fragment and paints the repeated groups of tables within opacity, transforms or clipping inside the same
    /// containers as their rows. Repeated groups of other tables stay with the caller.
    /// </summary>
    private IReadOnlyList<HtmlRenderVisual> SliceBlockVisuals(HtmlRenderFlowBlock block, double start, double end,
        PagedBlockFragment plan, out bool placesHeader, out bool placesFooter) {
        PagedBackgroundWindow window = ResolvePagedBackgroundWindow(start, plan);
        placesHeader = placesFooter = false;
        if (!_tablesRepeatedInsideEffects.TryGetValue(block, out ISet<string>? owners)) return SliceBlockVisuals(block, start, end, window);
        HtmlRenderSemanticGroup? header = plan.Header == null ? null : RepeatedTable(plan.Header.Visuals);
        HtmlRenderSemanticGroup? footer = plan.Footer == null ? null : RepeatedTable(plan.Footer.Visuals);
        placesHeader = header?.StructureElementKey is { } headerOwner && owners.Contains(headerOwner);
        placesFooter = footer?.StructureElementKey is { } footerOwner && owners.Contains(footerOwner);
        var placement = new RepeatedTableGroupPlacement(placesHeader ? plan.Header : null, header?.StructureElementKey,
            placesFooter ? plan.Footer : null, footer?.StructureElementKey);
        _repeatedGroupPlacement = placement;
        try {
            IReadOnlyList<HtmlRenderVisual> fragment = SliceBlockVisuals(block, start, end, window);
            if (placesHeader && placement.Above <= 0D) ReportTableRepeatSuppressed(block, header!.StructureElementKey, header.Source, true, true);
            if (placesFooter && placement.Below <= 0D) ReportTableRepeatSuppressed(block, footer!.StructureElementKey, footer.Source, false, true);
            return fragment;
        } finally {
            _repeatedGroupPlacement = null;
        }
    }

    /// <summary>Adds the repeated groups of a sliced table directly above and below its rows.</summary>
    private static void PlaceRepeatedTableGroups(RepeatedTableGroupPlacement placement, HtmlRenderSemanticGroup table, double height,
        List<HtmlRenderVisual> fragment) {
        if (placement.Above <= 0D && placement.Header is { } header && table.StructureElementKey == placement.HeaderOwner) {
            foreach (HtmlRenderVisual visual in header.Visuals) fragment.Add(visual.Translate(0D, -header.Height, fragment.Count));
            placement.Above = header.Height;
        }
        if (placement.Below <= 0D && placement.Footer is { } footer && table.StructureElementKey == placement.FooterOwner) {
            foreach (HtmlRenderVisual visual in footer.Visuals) fragment.Add(visual.Translate(0D, height, fragment.Count));
            placement.Below = footer.Height;
        }
    }

    /// <summary>The repeated groups of one page fragment and the room they have taken above and below its rows.</summary>
    private sealed class RepeatedTableGroupPlacement {
        internal RepeatedTableGroupPlacement(HtmlRenderContinuationGroup? header, string? headerOwner, HtmlRenderTrailingGroup? footer, string? footerOwner) {
            Header = header;
            HeaderOwner = headerOwner;
            Footer = footer;
            FooterOwner = footerOwner;
        }

        internal HtmlRenderContinuationGroup? Header { get; }
        internal string? HeaderOwner { get; }
        internal HtmlRenderTrailingGroup? Footer { get; }
        internal string? FooterOwner { get; }
        internal double Above { get; set; }
        internal double Below { get; set; }
    }

    // Finds the tables whose repeated groups need the containers of their rows, and those whose rows a page divides after
    // a vertical move. The place of a repeated group is not known there, so those keep their original occurrence only.
    // Like the footer scan below, this follows pending semantic-group translations through their
    // offsets instead of copying the subtree; only a table's position against its clips is read.
    private void CollectEffectTableOwners(IReadOnlyList<HtmlRenderVisual> visuals, bool insideEffect, bool insideMove,
        List<HtmlRenderClipGroup> clips, ISet<string> owners, ISet<string> movedOwners, HtmlRenderOffset[]? pending = null) {
        for (int index = 0; index < visuals.Count; index++) {
            HtmlRenderVisual visual = visuals[index];
            ChargeLayoutOperation("table repetition effect ownership");
            HtmlRenderOffset[]? childPending = pending;
            IReadOnlyList<HtmlRenderVisual>? children;
            if (visual is HtmlRenderSemanticGroup semantic
                && semantic.TryGetPendingTranslation(out IReadOnlyList<HtmlRenderVisual> source, out HtmlRenderOffset[] offsets)) {
                children = source;
                childPending = pending == null ? offsets : HtmlRenderOffset.Append(offsets, pending);
            } else {
                if (pending != null && visual is not HtmlRenderSemanticGroup && visual.PaintChildren != null) {
                    // Other containers rebase their own geometry, so read them as a pending read would.
                    visual = visual.TranslateThrough(pending, index);
                    childPending = null;
                }
                children = GetGroupChildren(visual);
            }
            bool hasEffect = insideEffect || visual is HtmlRenderEffectGroup or HtmlRenderPathClipGroup
                or HtmlRenderClipGroup { LegacyClipOwnerNodeId: not null };
            bool isMoved = insideMove || visual is HtmlRenderEffectGroup { TransformedBox: null or { DividesBeforeMoving: false } } effect
                && TryGetVerticalPaintTranslation(effect.Transform, out double moved) && Math.Abs(moved) > 0.0001D;
            bool pushedClip = visual is HtmlRenderClipGroup { IsViewportOverflow: false, IsFlowFragment: false };
            if (pushedClip) clips.Add((HtmlRenderClipGroup)visual);
            if (visual is HtmlRenderSemanticGroup table && IsTableFormattingGroup(table)
                && table.StructureElementKey is { } owner) {
                double tableX = table.X, tableY = table.Y;
                if (pending != null) {
                    foreach (HtmlRenderOffset offset in pending) {
                        tableX += offset.X;
                        tableY += offset.Y;
                    }
                }
                bool tableHasEffect = hasEffect;
                foreach (HtmlRenderClipGroup clip in clips) {
                    ChargeLayoutOperation("table repetition clip ownership");
                    tableHasEffect |= clip.ClipHorizontal && (tableX < clip.ClipX - 0.0001D
                            || tableX + table.Width > clip.ClipX + clip.ClipWidth + 0.0001D)
                        || clip.ClipVertical && (tableY < clip.ClipY - 0.0001D
                            || tableY + table.Height > clip.ClipY + clip.ClipHeight + 0.0001D);
                }
                if (isMoved) movedOwners.Add(owner);
                else if (tableHasEffect) owners.Add(owner);
            }
            if (children != null) CollectEffectTableOwners(children, hasEffect, isMoved, clips, owners, movedOwners, childPending);
            if (pushedClip) clips.RemoveAt(clips.Count - 1);
        }
    }

    // Pending semantic-group translations are followed through their offsets rather than
    // copied: a leaf's layout top after the offsets is all this scan needs.
    private bool HasForeignContentInTableFooterInterval(IReadOnlyList<HtmlRenderVisual> visuals,
        string owner, double start, double end, double verticalTranslation = 0D, HtmlRenderOffset[]? pending = null) {
        for (int index = 0; index < visuals.Count; index++) {
            HtmlRenderVisual visual = visuals[index];
            ChargeLayoutOperation("parallel table footer ownership");
            if (visual is HtmlRenderSemanticGroup table
                && IsTableFormattingGroup(table) && table.StructureElementKey == owner) continue;
            HtmlRenderOffset[]? childPending = pending;
            IReadOnlyList<HtmlRenderVisual>? children;
            if (visual is HtmlRenderSemanticGroup semantic
                && semantic.TryGetPendingTranslation(out IReadOnlyList<HtmlRenderVisual> source, out HtmlRenderOffset[] offsets)) {
                children = source;
                childPending = pending == null ? offsets : HtmlRenderOffset.Append(offsets, pending);
            } else {
                if (pending != null && visual is not HtmlRenderSemanticGroup && visual.PaintChildren != null) {
                    // Other containers rebase their own geometry, so read them as a pending read would.
                    visual = visual.TranslateThrough(pending, index);
                    childPending = null;
                }
                children = visual switch {
                    HtmlRenderClipGroup group => group.Visuals,
                    HtmlRenderEffectGroup group => group.Visuals,
                    HtmlRenderLogicalTextGroup group => group.Visuals,
                    HtmlRenderPathClipGroup group => group.Visuals,
                    HtmlRenderLayoutRegion group => group.Visuals,
                    HtmlRenderSemanticGroup group => group.Visuals,
                    _ => null
                };
            }
            if (children != null) {
                double childTranslation = verticalTranslation;
                if (visual is HtmlRenderEffectGroup { TransformedBox: null or { DividesBeforeMoving: false } } effect
                    && TryGetVerticalPaintTranslation(effect.Transform, out double translation)) {
                    childTranslation += translation;
                }
                if (HasForeignContentInTableFooterInterval(children, owner, start, end, childTranslation, childPending)) return true;
            } else if (visual is HtmlRenderText or HtmlRenderImage or HtmlRenderDrawing or HtmlRenderFormField
                or HtmlRenderShape { IsAtomicReplacedPlaceholder: true }) {
                double layoutY = visual.LayoutY;
                if (childPending != null) {
                    foreach (HtmlRenderOffset offset in childPending) if (!offset.PaintOnly) layoutY += offset.Y;
                }
                double top = layoutY + verticalTranslation;
                if (top < end - 0.0001D && top + visual.LayoutHeight > start + 0.0001D) return true;
            }
        }
        return false;
    }

    private void ReportTableRepeatSuppressed(HtmlRenderFlowBlock block, string? owner, string? source, bool header, bool hasEffect) {
        string code = header ? HtmlRenderDiagnosticCodes.TableHeaderRepeatSuppressed : HtmlRenderDiagnosticCodes.TableFooterRepeatSuppressed;
        string detail = (hasEffect ? "effect-table-repetition;" : "parallel-table-repetition;") + (owner ?? block.Source);
        if (!_reportedParallelTableRepeats.Add(code + ";" + detail)) return;
        _diagnostics.Add(ComponentName, code,
            hasEffect ? "A table header or footer retains its original source occurrence because the vertical move of its transform exceeds the page margin."
                : header ? "Parallel table headers retain their original source occurrence because independent repetition offsets are not qualified."
                : "A table footer retains its original source occurrence because repeating it would skip neighboring content.",
            OfficeDiagnosticSeverity.Warning, source ?? block.Source, detail, OfficeConversionLossKind.Approximation);
    }

    private void ReportSharedTableRepetitionLoss(HtmlRenderFlowBlock block, double fragmentEnd) {
        if (!_suppressedParallelTableRepeats.TryGetValue(block, out IReadOnlyList<SuppressedTableRepeat>? groups)) return;
        foreach (SuppressedTableRepeat group in groups) {
            // Eligibility filtering is conservative. Report loss only when an
            // actual page boundary fragments the rejected table's content or paint.
            if (fragmentEnd > group.Start + 0.0001D && fragmentEnd < group.End - 0.0001D) {
                ReportTableRepeatSuppressed(block, group.Owner, group.Source, group.Header, group.HasEffect);
            }
        }
    }

    private sealed record SuppressedTableRepeat(string? Owner, string? Source, bool Header, double Start, double End, bool HasEffect);
}
