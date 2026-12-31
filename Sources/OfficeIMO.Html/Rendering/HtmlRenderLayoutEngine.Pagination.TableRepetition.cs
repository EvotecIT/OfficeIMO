namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // The tables of a block whose repeated groups are painted inside the opacity, transforms and clips around the table.
    private readonly Dictionary<HtmlRenderFlowBlock, ISet<string>> _tablesRepeatedInsideEffects = new();

    private HtmlRenderFlowBlock QualifySharedTableRepetition(HtmlRenderFlowBlock block) {
        if (block.ContinuationGroups.Count == 0 && block.TrailingGroups.Count == 0) return block;
        var effectOwners = new HashSet<string>(StringComparer.Ordinal);
        var movedOwners = new HashSet<string>(StringComparer.Ordinal);
        CollectEffectTableOwners(block.Visuals, false, false, new List<HtmlRenderClipGroup>(), effectOwners, movedOwners);
        // The backgrounds and borders of boxes around a table continue beside its repeated groups, beneath them.
        if (ResolveDividedBoxes(block) != null) effectOwners.UnionWith(block.ContinuationGroups.Select(group => group.Visuals)
            .Concat(block.TrailingGroups.Select(group => group.Visuals)).Select(visuals => RepeatedTable(visuals)?.StructureElementKey)
            .OfType<string>().Where(owner => !movedOwners.Contains(owner)));
        // The tables are found in one pass, which stops at the last table asked for.
        var tables = new Dictionary<string, HtmlRenderSemanticGroup>(StringComparer.Ordinal);
        using IEnumerator<HtmlRenderVisual> remainingVisuals = EnumeratePageFloatVisuals(block.Visuals).GetEnumerator();
        var tablePaintEnds = new Dictionary<string, double>(StringComparer.Ordinal);
        double DiagnosticEnd(string? owner, double sourceEnd) {
            if (owner == null) return sourceEnd;
            if (!tablePaintEnds.TryGetValue(owner, out double paintEnd)) {
                while (!tables.ContainsKey(owner) && remainingVisuals.MoveNext()) {
                    ChargeLayoutOperation("table repetition painted extent");
                    if (remainingVisuals.Current is HtmlRenderSemanticGroup { StructureElementKey: { } key } found
                        && IsTableFormattingGroup(found) && !tables.ContainsKey(key)) tables.Add(key, found);
                }
                paintEnd = tables.TryGetValue(owner, out HtmlRenderSemanticGroup? table)
                    ? LastAtomicParallelVisualBottom(new[] { table }, includePaintAndMetadata: true) : sourceEnd;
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
        var ownerSpans = new HtmlRenderFragmentIndex.Spans(headers.Length == 0 ? 0 : owners.Length, index => (owners[index].Start, owners[index].End));
        var overlapping = new List<int>();
        var suppressed = new List<SuppressedTableRepeat>();
        var continuations = new List<HtmlRenderContinuationGroup>();
        foreach (var header in headers) {
            bool hasEffect = header.Table?.StructureElementKey is { } headerOwner && movedOwners.Contains(headerOwner);
            bool parallel = false;
            overlapping.Clear();
            ownerSpans.AddTouching(header.Group.StartsAfter, header.Group.EndsAt, overlapping);
            foreach (int index in overlapping) {
                var other = owners[index];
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
        HtmlRenderSemanticGroup?[] footerTables = block.TrailingGroups.Select(group => RepeatedTable(group.Visuals)).ToArray();
        var foreignContent = new FooterForeignContent(block.TrailingGroups, footerTables);
        FindForeignContentInTableFooters(block.Visuals, foreignContent);
        for (int index = 0; index < footerTables.Length; index++) {
            HtmlRenderTrailingGroup group = block.TrailingGroups[index];
            HtmlRenderSemanticGroup? table = footerTables[index];
            string? owner = table?.StructureElementKey;
            bool hasEffect = owner != null && movedOwners.Contains(owner);
            // Consuming a repeated footer advances the shared source offset past
            // its original footer. That interval must contain no other content.
            // Assess the complete scene so later anonymous chunks and ordinary
            // paragraphs participate alongside other floats.
            bool parallel = foreignContent.Found[index];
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

    /// <summary>The table of repeated rows, not one inside a positioned box beside or within them.</summary>
    private HtmlRenderSemanticGroup? RepeatedTable(IEnumerable<HtmlRenderVisual> visuals) {
        foreach (HtmlRenderVisual visual in visuals) {
            if (visual.IsOutOfFlowPaint) continue;
            if (visual is HtmlRenderSemanticGroup group && IsTableFormattingGroup(group)) return group;
            if (visual.PaintChildren is { Count: > 0 } children && RepeatedTable(children) is { } table) return table;
        }
        return null;
    }

    /// <summary>
    /// Slices a page fragment and paints the repeated groups of tables within opacity, transforms or clipping inside the same
    /// containers as their rows. Repeated groups of other tables stay with the caller.
    /// </summary>
    private IReadOnlyList<HtmlRenderVisual> SliceBlockVisuals(HtmlRenderFlowBlock block, double start, double end,
        PagedBlockFragment plan, out bool placesHeader, out bool placesFooter) {
        PagedBackgroundWindow window = ResolvePagedBackgroundWindow(start, plan);
        placesHeader = placesFooter = false;
        DividedBoxes? boxes = ResolveDividedBoxes(block);
        if (!_tablesRepeatedInsideEffects.TryGetValue(block, out ISet<string>? owners) && boxes == null) return SliceBlockVisuals(block, start, end, window);
        HtmlRenderSemanticGroup? header = plan.Header == null ? null : RepeatedTable(plan.Header.Visuals);
        HtmlRenderSemanticGroup? footer = plan.Footer == null ? null : RepeatedTable(plan.Footer.Visuals);
        placesHeader = header?.StructureElementKey is { } headerOwner && owners?.Contains(headerOwner) == true;
        placesFooter = footer?.StructureElementKey is { } footerOwner && owners?.Contains(footerOwner) == true;
        // Content after the last footer of a table can follow on this page. Boxes around both keep their edges for its end.
        bool endsPage = plan.Footer == null || end < plan.Footer.ContentEndsAt - 0.0001D;
        var division = new BoxDivision(boxes, start, end, window.End, plan.RepeatsEdges && plan.StartsPage, plan.RepeatsEdges && endsPage) {
            Header = placesHeader ? plan.Header : null,
            HeaderOwner = header?.StructureElementKey,
            Footer = placesFooter ? plan.Footer : null,
            FooterOwner = footer?.StructureElementKey,
            PageHeader = plan.Header,
            PageFooter = plan.Footer
        };
        _boxDivision = division;
        try {
            IReadOnlyList<HtmlRenderVisual> fragment = SliceBlockVisuals(block, start, end, window);
            if (placesHeader && !division.PlacedHeader) ReportTableRepeatSuppressed(block, header!.StructureElementKey, header.Source, true, true);
            if (placesFooter && !division.PlacedFooter) ReportTableRepeatSuppressed(block, footer!.StructureElementKey, footer.Source, false, true);
            return fragment;
        } finally {
            _boxDivision = null;
        }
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

    /// <summary>The footers of a block, and those that other content lies beside.</summary>
    private sealed class FooterForeignContent {
        private readonly string?[] _owners;
        private readonly double[] _starts;
        private readonly double[] _ends;
        private readonly HtmlRenderFragmentIndex.Spans _spans;
        private readonly List<int> _touched = new();
        private readonly string? _singleOwner;

        internal FooterForeignContent(IReadOnlyList<HtmlRenderTrailingGroup> groups, HtmlRenderSemanticGroup?[] tables) {
            _owners = tables.Select(table => table?.StructureElementKey).ToArray();
            _starts = groups.Select(group => group.ContentEndsAt).ToArray();
            _ends = groups.Select(group => group.SourceEndsAt).ToArray();
            _spans = new HtmlRenderFragmentIndex.Spans(groups.Count, index => (_starts[index], _ends[index]));
            Found = new bool[groups.Count];
            Remaining = _owners.Count(owner => owner != null);
            string[] distinct = _owners.OfType<string>().Distinct(StringComparer.Ordinal).Take(2).ToArray();
            _singleOwner = distinct.Length == 1 ? distinct[0] : null;
        }

        internal bool[] Found { get; }
        /// <summary>The footers without other content so far.</summary>
        internal int Remaining { get; private set; }
        /// <summary>Whether no other table has a footer, so that the content of this one needs no reading.</summary>
        internal bool AreAllIn(string table) => _singleOwner == table;
        /// <summary>The tables around the visual being read.</summary>
        internal List<string> Tables { get; } = new();

        /// <summary>Marks the footers beside a visual that is not in their table. Returns the number compared.</summary>
        internal int Mark(double top, double bottom) {
            _touched.Clear();
            _spans.AddTouching(top, bottom, _touched);
            foreach (int index in _touched) {
                if (Found[index] || _owners[index] is not { } owner
                    || !(top < _ends[index] - 0.0001D && bottom > _starts[index] + 0.0001D) || Tables.Contains(owner)) continue;
                Found[index] = true;
                Remaining--;
            }
            return _touched.Count;
        }
    }

    // Pending semantic-group translations are followed through their offsets rather than
    // copied: a leaf's layout top after the offsets is all this scan needs.
    private void FindForeignContentInTableFooters(IReadOnlyList<HtmlRenderVisual> visuals, FooterForeignContent footers,
        double verticalTranslation = 0D, HtmlRenderOffset[]? pending = null) {
        for (int index = 0; index < visuals.Count && footers.Remaining > 0; index++) {
            HtmlRenderVisual visual = visuals[index];
            ChargeLayoutOperation("parallel table footer ownership");
            string? owner = visual is HtmlRenderSemanticGroup table && IsTableFormattingGroup(table) ? table.StructureElementKey : null;
            if (owner != null && footers.AreAllIn(owner)) continue;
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
                if (owner != null) footers.Tables.Add(owner);
                FindForeignContentInTableFooters(children, footers, childTranslation, childPending);
                if (owner != null) footers.Tables.RemoveAt(footers.Tables.Count - 1);
            } else if (visual is HtmlRenderText or HtmlRenderImage or HtmlRenderDrawing or HtmlRenderFormField
                or HtmlRenderShape { IsAtomicReplacedPlaceholder: true }) {
                double layoutY = visual.LayoutY;
                if (childPending != null) {
                    foreach (HtmlRenderOffset offset in childPending) if (!offset.PaintOnly) layoutY += offset.Y;
                }
                double top = layoutY + verticalTranslation;
                ChargeLayoutOperations(footers.Mark(top, top + visual.LayoutHeight), "parallel table footer ownership");
            }
        }
    }

    private void ReportTableRepeatSuppressed(HtmlRenderFlowBlock block, string? owner, string? source, bool header, bool hasEffect) {
        string code = header ? HtmlRenderDiagnosticCodes.TableHeaderRepeatSuppressed : HtmlRenderDiagnosticCodes.TableFooterRepeatSuppressed;
        string detail = (hasEffect ? "effect-table-repetition;" : "parallel-table-repetition;") + (owner ?? block.Source);
        if (!_reportedParallelTableRepeats.Add(code + ";" + detail)) return;
        _diagnostics.Add(ComponentName, code,
            hasEffect ? "A table header or footer retains its original source occurrence because the transform around it moves all rows as one."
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
