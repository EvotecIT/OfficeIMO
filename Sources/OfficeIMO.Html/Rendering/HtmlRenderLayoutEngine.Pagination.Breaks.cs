namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private double SkipUnpaintedLeadingMarginAtPageStart(HtmlRenderFlowBlock block, double start,
        HtmlFragmentationScope fragmentationScope = HtmlFragmentationScope.Page) {
        // Flex items do not collapse adjoining margins. A completed item's
        // bottom margin can be immediately followed by the next item's top
        // margin; truncate each unpainted interval without treating it as a
        // content continuation or crossing retained paint/metadata.
        while (start < block.Height - 0.0001D) {
            double next = SkipOneUnpaintedLeadingMarginAtPageStart(block, start, fragmentationScope);
            if (next <= start + 0.0001D) break;
            start = next;
        }
        return start;
    }

    private double SkipOneUnpaintedLeadingMarginAtPageStart(HtmlRenderFlowBlock block, double start, HtmlFragmentationScope fragmentationScope) {
        double discardableMargin = ResolvePageStartDiscardableMargin(block, start);
        if (discardableMargin <= 0.0001D) return start;

        double afterMargin = Math.Min(block.Height, start + discardableMargin);
        if (block.ForcedBreaks.Any(item => IsForcedBreakForScope(item.Target, fragmentationScope) && item.Offset > start + 0.0001D && item.Offset <= afterMargin + 0.0001D)
            || block.RunningStringAssignments.Any(item => item.Offset >= start - 0.0001D && item.Offset < afterMargin - 0.0001D)
            || SliceBlockVisuals(block, start, afterMargin).Any(visual =>
                ContainsPageStartMarginContent(visual, block))) {
            return start;
        }

        return afterMargin;
    }

    private static double ResolvePageStartDiscardableMargin(HtmlRenderFlowBlock block, double start) {
        double discardableMargin = block.HasCollapsibleMargins
            && block.CollapsibleMarginBottom > 0.0001D
            && Math.Abs(start - (block.Height - block.CollapsibleMarginBottom)) <= 0.0001D
                ? block.CollapsibleMarginBottom
                : 0D;
        foreach (HtmlInlineBreakProgress progress in HtmlRenderFragmentIndex.InlineBreakProgress(block, start)) {
            if (Math.Abs(progress.Offset - start) > 0.0001D || !(progress.IsBlockEntry || progress.IsBlockExit || progress.IsFlexGap)
                || progress.PageStartDiscardableMargin <= 0.0001D) continue;
            discardableMargin = progress.PageStartDiscardableMargin;
            break;
        }
        return discardableMargin;
    }

    private bool ContainsPageStartMarginContent(HtmlRenderVisual visual, HtmlRenderFlowBlock spacingBlock) {
        // Print-fitting boxes and empty wrappers measure layout but do not paint.
        // Retain every other leaf, including navigation and bookmark metadata.
        if (visual is HtmlRenderLayoutBox) return false;
        // A body's continuous background paints through margins and row gaps.
        // Discarding spacing must not mistake the backdrop for content or discard borders,
        // positioned paint, navigation metadata, or other authored boxes.
        if (visual is HtmlRenderShape shape && !shape.IsAtomicReplacedPlaceholder
            && (ReferenceEquals(spacingBlock.OwnerElement, _document.Body) && shape.Source == spacingBlock.Source
                || spacingBlock.OwnerElement is { } owner && IsAbsoluteDocumentRoot(owner)
                    && shape.CanExtendFragmentBackground && _document.Body is { } body && !_registeredAbsoluteElements.Contains(body)
                    && shape.Source == HtmlRenderStyleResolver.DescribeSource(body))
            && shape.LinkUri == null
            && shape.InnerShape.Kind == OfficeIMO.Drawing.OfficeShapeKind.Rectangle
            && shape.InnerShape.StrokeWidth <= 0D
            && shape.Width >= spacingBlock.Width - 0.0001D
            && shape.Height >= spacingBlock.Height - 0.0001D) return false;
        IReadOnlyList<HtmlRenderVisual>? children = GetGroupChildren(visual);
        return children == null || children.Any(child => ContainsPageStartMarginContent(child, spacingBlock));
    }

    private static double FindFragmentEnd(HtmlRenderFlowBlock block, double start, double available, double? maximumEnd = null,
        double fullPageHeight = 0D, HtmlRenderTrailingGroup? reservedFooter = null,
        HtmlFragmentationScope fragmentationScope = HtmlFragmentationScope.Page,
        bool isFreshFragmentainer = true, Func<double, double>? edgesBelow = null) {
        double limit = Math.Min(maximumEnd ?? block.Height, Math.Min(block.Height, start + available));
        IReadOnlyList<double> offsets = block.BreakOffsets;
        // A page that ends a table also takes its footer, which can lie below the limit.
        IReadOnlyList<HtmlRenderAvoidBreakRange> avoidBreakRanges = HtmlRenderFragmentIndex.AvoidBreakRanges(block, start,
            Math.Max(limit, reservedFooter?.SourceEndsAt ?? limit));
        IReadOnlyList<HtmlRenderLineBreakGroup> lineBreakGroups = HtmlRenderFragmentIndex.LineBreakGroups(block, start, limit);
        if (block.SafeBreakRanges.Count > 0) {
            var candidates = new SortedSet<double>();
            for (int index = UpperBound(offsets, start); index < offsets.Count && offsets[index] <= limit; index++) candidates.Add(offsets[index]);
            // The ranges are in order and do not overlap, so those before this page are skipped.
            for (int index = Math.Max(0, UpperBoundOfRanges(start) - 1); index < block.SafeBreakRanges.Count; index++) {
                HtmlRenderBreakRange range = block.SafeBreakRanges[index];
                if (range.Start > limit + 0.0001D) break;
                Add(range.Start);
                Add(Math.Min(limit, range.End));
                if (edgesBelow != null && range.End > start && range.Start < limit) Add(limit - edgesBelow(Math.Min(limit, range.End)));
            }
            // Keeps and paragraph constraints can reject the available limit.
            // Their endpoints are the only additional positions where that
            // decision changes within a content-free interval.
            foreach (HtmlRenderAvoidBreakRange range in avoidBreakRanges) {
                if ((range.Scope & fragmentationScope) != 0) Add(range.Start);
            }
            foreach (HtmlRenderLineBreakGroup group in lineBreakGroups) {
                Add(group.Start);
                Add(group.End);
                foreach (double offset in group.Offsets) Add(offset);
            }
            offsets = candidates.ToArray();

            void Add(double candidate) {
                if (candidate <= start + 0.0001D || candidate > limit + 0.0001D) return;
                int following = UpperBoundOfRanges(candidate);
                if (following > 0 && candidate <= block.SafeBreakRanges[following - 1].End) candidates.Add(candidate);
            }

            int UpperBoundOfRanges(double value) {
                int low = 0, high = block.SafeBreakRanges.Count;
                while (low < high) {
                    int middle = low + ((high - low) >> 1);
                    if (block.SafeBreakRanges[middle].Start <= value) low = middle + 1;
                    else high = middle;
                }
                return low;
            }
        }
        for (int index = UpperBound(offsets, limit + 0.0001D) - 1; index >= 0; index--) {
            double offset = offsets[index];
            if (offset <= start + 0.0001D) break;
            // Cloned boxes that continue on the next page need room for their edges here.
            if (edgesBelow != null && offset + edgesBelow(offset) > start + available + 0.0001D) continue;
            // Finishing the body with its reserved footer consumes the original
            // footer too. Authored keeps spanning that footer are then complete,
            // even though only body geometry belongs to the sliced fragment.
            double consumedEnd = reservedFooter != null && Math.Abs(offset - reservedFooter.ContentEndsAt) <= 0.0001D
                ? reservedFooter.SourceEndsAt : offset;
            if (IsAllowedLineBreak(block, start, offset, lineBreakGroups: lineBreakGroups)
                && !BreaksAvoidedRangeThatFitsPage(block, start, consumedEnd, fullPageHeight, limit,
                    fragmentationScope, isFreshFragmentainer, avoidBreakRanges)) return offset;
        }

        return start;
    }

    // Keep authored ranges intact. A synthetic flex-row keep is weaker when
    // moving the whole row would leave more than half the page unused.
    private static bool BreaksAvoidedRangeThatFitsPage(HtmlRenderFlowBlock block, double start, double candidate,
        double fullPageHeight, double pageLimit, HtmlFragmentationScope fragmentationScope = HtmlFragmentationScope.Page,
        bool isFreshFragmentainer = true, IReadOnlyList<HtmlRenderAvoidBreakRange>? avoidBreakRanges = null) =>
        fullPageHeight > 0D
        && (((fragmentationScope & HtmlFragmentationScope.Column) != 0
                && (block.AvoidBreakInsideScope & HtmlFragmentationScope.Column) != 0
                && start <= 0.0001D && candidate > 0.0001D && candidate < block.Height - 0.0001D
                && (block.Height <= fullPageHeight + 0.0001D || !isFreshFragmentainer))
            || (avoidBreakRanges ?? block.AvoidBreakRanges).Any(range =>
                (range.Scope & fragmentationScope) != 0
                && start <= range.Start + 0.0001D
                && candidate > range.Start + 0.0001D
                && candidate < range.End - 0.0001D
                && (range.StartsPage ? range.Start > start + 0.0001D : range.End - range.Start <= fullPageHeight + 0.0001D
                    || (range.Scope & fragmentationScope & HtmlFragmentationScope.Column) != 0
                        && (!isFreshFragmentainer || range.Start > start + 0.0001D))
                && !(range.Soft && pageLimit - range.Start > fullPageHeight * 0.5D + 0.0001D)));

    private static HtmlRenderTrailingGroup? ResolveTrailingGroup(HtmlRenderFlowBlock block, double start, double available, double fullPageHeight, out double fragmentLimit,
        Func<double, double>? edgesBelow = null) {
        HtmlRenderTrailingGroup? active = HtmlRenderFragmentIndex.TrailingGroups(block, start, start).FirstOrDefault(group => group.AppliesAt(start));
        if (active != null) {
            fragmentLimit = active.ContentEndsAt;
            return active;
        }

        HtmlRenderTrailingGroup? upcoming = HtmlRenderFragmentIndex.TrailingGroups(block, start, start + available)
            .Where(group => group.StartsAt > start + 0.0001D && group.StartsAt < start + available - 0.0001D)
            .OrderBy(group => group.StartsAt)
            .FirstOrDefault();
        if (upcoming == null) {
            fragmentLimit = block.Height;
            return null;
        }

        double candidateAvailable = Math.Max(0D, available - upcoming.Height);
        double candidateEnd = FindFragmentEnd(block, start, candidateAvailable, upcoming.ContentEndsAt, fullPageHeight, upcoming, edgesBelow: edgesBelow);
        if (candidateEnd > upcoming.StartsAt + 0.0001D) {
            fragmentLimit = upcoming.ContentEndsAt;
            return upcoming;
        }

        fragmentLimit = upcoming.StartsAt;
        return null;
    }

    private static bool IsAllowedLineBreak(HtmlRenderFlowBlock block, double start, double candidate, bool checkInteriorBreaks = false,
        IReadOnlyList<HtmlRenderLineBreakGroup>? lineBreakGroups = null) {
        // The margin depends only on the candidate. Resolve it once rather than for every
        // preceding paragraph, which made each candidate cost paragraphs x break records.
        bool? candidateStartsAfterMargin = null;
        foreach (HtmlRenderLineBreakGroup group in lineBreakGroups ?? block.LineBreakGroups) {
            // A final-line cut before a trailing paragraph margin leaves no widows.
            // Other final-line cuts must retain authored fixed-height flow.
            if (group.FinalLineMarginBreak && candidate >= group.End - 0.0001D
                && (candidateStartsAfterMargin ??= ResolvePageStartDiscardableMargin(block, candidate) > 0.0001D)) continue;
            IReadOnlyList<double> offsets = group.Offsets;
            int candidateIndex = UpperBound(offsets, candidate + 0.0001D) - 1;
            bool exactLineBreak = candidateIndex >= 0 && Math.Abs(offsets[candidateIndex] - candidate) <= 0.0001D;
            // A sibling or float can supply a break in the unpainted
            // line-box space between two text baselines.
            if (!exactLineBreak && (!(group.CheckInteriorBreaks || checkInteriorBreaks)
                || candidate <= group.Start + 0.0001D || candidate >= group.End - 0.0001D)) continue;
            int firstFragmentLine = UpperBound(offsets, start + 0.0001D);
            int fragmentLines = candidateIndex >= firstFragmentLine ? candidateIndex - firstFragmentLine + 1 : 0;
            int remainingLines = offsets.Count - candidateIndex - 1 + (group.HasImplicitFinalLine ? 1 : 0);
            if (fragmentLines < group.Orphans || remainingLines < group.Widows) return false;
        }

        return true;
    }

    private static int UpperBound(IReadOnlyList<double> values, double target) {
        int low = 0;
        int high = values.Count;
        while (low < high) {
            int middle = low + ((high - low) >> 1);
            if (values[middle] <= target) low = middle + 1;
            else high = middle;
        }

        return low;
    }

    private static bool HasInternalForcedBreak(HtmlRenderFlowBlock block) =>
        TryGetNextForcedBreak(block.ForcedBreaks, 0D, out HtmlRenderForcedBreak? forcedBreak)
        && forcedBreak!.Offset < block.Height - 0.0001D;

    private static bool TryGetNextForcedBreak(
        IReadOnlyList<HtmlRenderForcedBreak> forcedBreaks,
        double offset,
        out HtmlRenderForcedBreak? forcedBreak,
        ISet<object>? consumedBoundaries = null,
        bool includeProjectedBoundaries = false) =>
        TryGetNextForcedBreak(forcedBreaks, offset, out forcedBreak, out _, consumedBoundaries, includeProjectedBoundaries);

    // Reports the break entries the cursor examined, which callers charge to the layout budget.
    private static bool TryGetNextForcedBreak(
        IReadOnlyList<HtmlRenderForcedBreak> forcedBreaks,
        double offset,
        out HtmlRenderForcedBreak? forcedBreak,
        out int inspected,
        ISet<object>? consumedBoundaries = null,
        bool includeProjectedBoundaries = false) {
        int low = 0;
        int high = forcedBreaks.Count;
        inspected = 0;
        double target = offset + (consumedBoundaries == null ? 0.0001D : -0.0001D);
        while (low < high) {
            inspected++;
            int middle = low + ((high - low) >> 1);
            if (forcedBreaks[middle].Offset <= target) low = middle + 1;
            else high = middle;
        }

        bool skipsProjected = consumedBoundaries != null && !includeProjectedBoundaries;
        while (low < forcedBreaks.Count) {
            if (skipsProjected) {
                low = HtmlRenderForcedBreakBoundaryIndex.NextUnprojected(forcedBreaks, low, out int skipped);
                inspected += skipped;
                if (low >= forcedBreaks.Count) break;
            }
            inspected++;
            HtmlRenderForcedBreak item = forcedBreaks[low];
            if (IsForcedPageBreak(item.Target)
                && (consumedBoundaries == null
                    || !consumedBoundaries.Contains(item.Boundary)
                    && !(item.Edge == HtmlRenderBreakEdge.Leading && item.Offset <= 0.0001D))) break;
            low++;
        }
        forcedBreak = low < forcedBreaks.Count ? forcedBreaks[low] : null;
        if (forcedBreak != null && consumedBoundaries != null && includeProjectedBoundaries) {
            // Adjacent after/before declarations and a named-page change share
            // one source boundary. A flex gap can separate their source offsets;
            // retain the first cut while combining page-side and name controls.
            forcedBreak = FoldForcedPageBoundary(forcedBreaks, low, forcedBreaks.Count, out int folded);
            inspected += folded;
        }
        return forcedBreak != null;
    }

    /// <summary>Combines one logical boundary without changing its physical cut or source ownership.</summary>
    /// <remarks>
    /// Reports the entries examined, including the boundary lookup's own scan or index build, so callers can
    /// charge the layout operation budget for the work done.
    /// </remarks>
    private static HtmlRenderForcedBreak FoldForcedPageBoundary(
        IReadOnlyList<HtmlRenderForcedBreak> forcedBreaks, int firstIndex, int endIndex, out int inspected) {
        HtmlRenderForcedBreak first = forcedBreaks[firstIndex];
        HtmlRenderForcedBreak last = first;
        HtmlRenderForcedBreak? side = null;
        string? pageName = first.PageName;
        bool changesPageName = first.ChangesPageName;
        // Visit only this boundary's entries, in the ascending order a full scan would use.
        // The lookup reports any scan or index build it performed, so the fold charges that work too.
        IReadOnlyList<int> sameBoundary = HtmlRenderForcedBreakBoundaryIndex.Of(forcedBreaks, first.Boundary, out inspected);
        for (int position = HtmlRenderForcedBreakBoundaryIndex.FirstAtOrAfter(sameBoundary, firstIndex); position < sameBoundary.Count; position++) {
            int index = sameBoundary[position];
            if (index >= endIndex) break;
            inspected++;
            HtmlRenderForcedBreak candidate = forcedBreaks[index];
            if (!IsForcedPageBreak(candidate.Target)) continue;
            last = candidate;
            // A plain page force, including a named-page marker, cannot erase
            // a side requirement. The following child's side wins over an
            // after declaration even when signed flow reverses their offsets.
            if (candidate.Target is HtmlPageBreakTarget.Left or HtmlPageBreakTarget.Right
                && (side == null || side.IsAfter || !candidate.IsAfter)) side = candidate;
            if (candidate.ChangesPageName) {
                pageName = candidate.PageName;
                changesPageName = true;
            }
        }
        return ReferenceEquals(first, last) ? first
            : new HtmlRenderForcedBreak(first.Offset, side?.Target ?? last.Target, pageName, changesPageName,
                first.Boundary, first.Edge, first.IsAfter, first.Projected, first.AdvancesFollowingFlow, first.GapBefore);
    }

    private HtmlPageBreakTarget ResolveForcedBreakAt(IReadOnlyList<HtmlRenderForcedBreak> forcedBreaks, double offset) =>
        ResolveForcedBoundaryAt(forcedBreaks, offset)?.Target ?? HtmlPageBreakTarget.None;

    /// <summary>Combines forced types; only a later page-side value replaces an existing side.</summary>
    private static HtmlPageBreakTarget CombineForcedPageTargets(HtmlPageBreakTarget earlier, HtmlPageBreakTarget later) =>
        !IsForcedPageBreak(later) ? earlier
            : later is HtmlPageBreakTarget.Left or HtmlPageBreakTarget.Right ? later
            : earlier is HtmlPageBreakTarget.Left or HtmlPageBreakTarget.Right ? earlier : later;

    private HtmlPageBreakTarget ResolveRootBreakBefore(HtmlRenderFlowBlock block) {
        HtmlPageBreakTarget target = CombineForcedPageTargets(
            IsForcedPageBreak(block.BreakBefore) ? block.BreakBefore : HtmlPageBreakTarget.None,
            ResolveForcedBreakAt(block.ForcedBreaks, 0D));
        foreach (HtmlRenderForcedBreak item in block.ForcedBreaks) {
            CheckCancellation();
            ChargeLayoutOperation("leading page boundary resolution");
            // A collapsed parent margin can translate a logical entry away
            // from zero. Projected entries already own physical destination space.
            if (item.Edge == HtmlRenderBreakEdge.Leading && !item.Projected)
                target = CombineForcedPageTargets(target, item.Target);
        }
        return target;
    }

    private HtmlPageBreakTarget ResolveRootBreakAfter(HtmlRenderFlowBlock block) =>
        CombineForcedPageTargets(ResolveForcedBreakAt(block.ForcedBreaks, block.Height), block.BreakAfter);

    /// <summary>Skips an empty initial run that has entered no source content on the physical page.</summary>
    private void ConsumeUnenteredPageBoundaries(HtmlRenderFlowBlock block, ISet<object> consumedBoundaries) {
        if (block.ForcedBreaks.Count == 0 || block.ForcedBreaks[0].Offset > 0.0001D) return;
        ChargeLayoutOperations(2L * block.ForcedBreaks.Count, "unentered physical boundary qualification");
        var namedBoundaries = new HashSet<object>(block.ForcedBreaks
            .Where(item => item.ChangesPageName).Select(item => item.Boundary));
        foreach (HtmlRenderForcedBreak item in block.ForcedBreaks) {
            if (item.Offset > 0.0001D) break;
            if (item.Target == HtmlPageBreakTarget.Page && item.IsAfter && !item.Projected
                && !item.AdvancesFollowingFlow && !namedBoundaries.Contains(item.Boundary))
                consumedBoundaries.Add(item.Boundary);
        }
    }

    /// <summary>Consumes one source boundary or the shared physical destination of an already projected empty run.</summary>
    private void ConsumePagedForcedBreak(HtmlRenderFlowBlock block, HtmlRenderForcedBreak forcedBreak,
        ISet<object> consumedBoundaries) {
        consumedBoundaries.Add(forcedBreak.Boundary);
        if (!forcedBreak.Projected) return;
        // Projection has already merged an initial empty run into one physical
        // move. Its coincident destination markers must not create new pages.
        int first = 0;
        int end = block.ForcedBreaks.Count;
        while (first < end) {
            int middle = first + ((end - first) >> 1);
            if (block.ForcedBreaks[middle].Offset < forcedBreak.Offset - 0.0001D) first = middle + 1;
            else end = middle;
        }
        for (int index = first; index < block.ForcedBreaks.Count; index++) {
            ChargeLayoutOperation("projected physical boundary consumption");
            HtmlRenderForcedBreak item = block.ForcedBreaks[index];
            if (item.Offset > forcedBreak.Offset + 0.0001D) break;
            if (item.Projected) consumedBoundaries.Add(item.Boundary);
        }
    }

    /// <summary>A block that is laid out again has new boundaries. Those that already started this page do not start another.</summary>
    private void CarryConsumedForcedBreaks(HtmlRenderFlowBlock before, HtmlRenderFlowBlock after, double offset, ISet<object> consumedBoundaries) {
        ChargeLayoutOperations((long)before.ForcedBreaks.Count + after.ForcedBreaks.Count, "consumed boundary transfer");
        int consumed = BoundariesAt(before).Count(consumedBoundaries.Contains);
        foreach (object boundary in BoundariesAt(after).Take(consumed).ToArray()) consumedBoundaries.Add(boundary);

        IEnumerable<object> BoundariesAt(HtmlRenderFlowBlock block) => block.ForcedBreaks
            .Where(item => Math.Abs(item.Offset - offset) <= 0.0001D && IsForcedPageBreak(item.Target))
            .Select(item => item.Boundary).Distinct();
    }

    private HtmlRenderForcedBreak? ResolveForcedBoundaryAt(IReadOnlyList<HtmlRenderForcedBreak> forcedBreaks, double offset) {
        if (forcedBreaks.Count == 0) return null;
        CheckCancellation();
        int selected = -1;
        int rangeStart = -1;
        int rangeEnd = forcedBreaks.Count;
        // The list is ordered by offset, so the entries before the coincident range need no visit.
        int low = 0;
        int high = forcedBreaks.Count;
        long inspected = 0L;
        while (low < high) {
            inspected++;
            int middle = low + ((high - low) >> 1);
            if (forcedBreaks[middle].Offset < offset - 0.0001D) low = middle + 1;
            else high = middle;
        }
        for (int index = low; index < forcedBreaks.Count; index++) {
            inspected++;
            HtmlRenderForcedBreak forcedBreak = forcedBreaks[index];
            if (forcedBreak.Offset > offset + 0.0001D) { rangeEnd = index; break; }
            if (rangeStart < 0) rangeStart = index;
            if (IsForcedPageBreak(forcedBreak.Target)) selected = index;
        }
        if (selected < 0) {
            ChargeLayoutOperations(inspected, "coincident forced page boundary resolution");
            return null;
        }
        // Distinct empty siblings at one offset remain separate boundaries.
        // Fold only the selected boundary, starting at its first occurrence.
        for (int index = rangeStart; index < selected; index++) {
            inspected++;
            if (IsForcedPageBreak(forcedBreaks[index].Target)
                && ReferenceEquals(forcedBreaks[index].Boundary, forcedBreaks[selected].Boundary)) {
                selected = index;
                break;
            }
        }
        HtmlRenderForcedBreak folded = FoldForcedPageBoundary(forcedBreaks, selected, rangeEnd, out int foldInspected);
        // Charge the entries examined rather than the whole list: a long document resolves a boundary per page.
        ChargeLayoutOperations(inspected + foldInspected, "coincident forced page boundary resolution");
        return folded;
    }

    private static string? ResolvePageNameAt(IReadOnlyList<HtmlRenderForcedBreak> forcedBreaks, double offset,
        string? currentPageName, object? boundary = null) {
        string? pageName = currentPageName;
        foreach (HtmlRenderForcedBreak forcedBreak in forcedBreaks) {
            if (forcedBreak.Offset < offset - 0.0001D) continue;
            if (forcedBreak.Offset > offset + 0.0001D) break;
            if (forcedBreak.ChangesPageName && (boundary == null || ReferenceEquals(boundary, forcedBreak.Boundary)))
                pageName = forcedBreak.PageName;
        }
        return pageName;
    }
}
