namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>The same object for all paint of a float.</summary>
    private sealed class FloatPaint {
    }

    /// <summary>Whether a float or a positioned box in columns goes on below an offset. Only the content around it could start there with new lines.</summary>
    private bool CutsBoxBesideText(HtmlRenderFlowBlock block, double offset) {
        if (!_hasColumnBoxParts && !MayHaveFloatingElements()) return false;
        var above = new HashSet<object>();
        var below = new HashSet<object>();
        var pending = new Stack<(HtmlRenderVisual Visual, object? Box)>(block.Visuals.Select(visual => (visual, (object?)null)));
        while (pending.Count > 0) {
            CheckCancellation();
            ChargeLayoutOperation("boxes beside text at a page end");
            (HtmlRenderVisual visual, object? box) = pending.Pop();
            if ((visual.PaintPhase == HtmlRenderPaintPhase.Float || visual.AtomicSourcePaintPhase == HtmlRenderPaintPhase.Float)
                && visual.LayoutY < offset - 0.0001D && visual.LayoutY + visual.LayoutHeight > offset + 0.0001D) return true;
            box ??= visual.PaintProjectionIdentity is ColumnBoxPart part ? part.Box : visual.PaintProjectionIdentity as FloatPaint;
            if (visual.InvariantPaintChildren is { } children) {
                // A group can start above its first paint.
                foreach (HtmlRenderVisual child in children) pending.Push((child, box));
            } else if (box != null) {
                (visual.LayoutY < offset - 0.0001D ? above : below).Add(box);
            }
        }
        return above.Overlaps(below);
    }

    private HtmlRenderDocument RenderPaged(IReadOnlyList<HtmlRenderFlowBlock> blocks) {
        _runningStringValues.Clear();
        _rootFlowFragments.Clear();
        _currentPageRunningStringAssignments.Clear();
        _pageRunningStringAssignments.Clear();
        _currentRunningStringPage = new HtmlCssRunningStringPageContext(_runningStringValues);
        string? currentPageName = blocks.Count > 0 ? blocks[0].PageName : null;
        HtmlCssPageGeometry pageGeometry = _pageRules.ResolveGeometry(1, currentPageName, _options);
        SetActivePageGeometry(pageGeometry);
        double pageWidth = pageGeometry.Width;
        double pageHeight = pageGeometry.Height;
        double contentHeight = ResolvePageBodyContentHeight(1, pageGeometry);
        ValidateSurface(pageWidth, pageHeight);
        PrepareGlobalPositionedRequests(
            includeRoot: true,
            pageWidth,
            pageHeight,
            pageGeometry.ContentWidth,
            Math.Max(1D, contentHeight));
        BuildRootStackingPaintOrders(blocks);

        var pages = new List<HtmlRenderPage>();
        var visuals = CreatePageVisuals(pageWidth, pageHeight, pageGeometry);
        double y = ResolvePageBodyTop(1, pageGeometry);
        if (_options.FlowPlacement is { } flow) {
            y += flow.StartOffset;
            flow.FirstPieceHeight = 0D;
            // Markers without height, such as those of running elements, take no place of their own.
            foreach (HtmlRenderFlowBlock block in blocks) {
                flow.FirstPieceHeight = FirstKeptContentExtent(block.ForPagination());
                if (flow.FirstPieceHeight > 0.0001D) break;
            }
        }
        void BeginPage(string? pageName) {
            pageGeometry = _pageRules.ResolveGeometry(pages.Count + 1, pageName, _options);
            SetActivePageGeometry(pageGeometry);
            pageWidth = pageGeometry.Width;
            pageHeight = pageGeometry.Height;
            contentHeight = ResolvePageBodyContentHeight(pages.Count + 1, pageGeometry);
            ValidateSurface(pageWidth, pageHeight);
            visuals = CreatePageVisuals(pageWidth, pageHeight, pageGeometry);
            y = ResolvePageBodyTop(pages.Count + 1, pageGeometry);
        }
        for (int index = 0; index < blocks.Count; index++) {
            CheckCancellation();
            _pageContinuation = null;
            HtmlRenderFlowBlock block = blocks[index];
            bool hasPageContent = y > ResolvePageBodyTop(pages.Count + 1, pageGeometry) + 0.0001D;
            if (!string.Equals(currentPageName, block.PageName, StringComparison.Ordinal)) {
                if (hasPageContent) CommitPage(pages, visuals, pageGeometry, currentPageName);
                BeginPage(block.PageName);
                block = RelayoutTopLevelBlockForPage(block, pageGeometry).ForPagination();
                hasPageContent = false;
            } else {
                block = RelayoutTopLevelBlockForPage(block, pageGeometry).ForPagination();
            }

            if (!hasPageContent) currentPageName = block.PageName;
            HtmlPageBreakTarget breakBefore = ResolveRootBreakBefore(block);
            if (breakBefore != HtmlPageBreakTarget.None) {
                ApplyBreakBefore(breakBefore, pages, ref visuals, ref y, ref pageGeometry, currentPageName);
                pageWidth = pageGeometry.Width;
                pageHeight = pageGeometry.Height;
                contentHeight = ResolvePageBodyContentHeight(pages.Count + 1, pageGeometry);
                hasPageContent = y > ResolvePageBodyTop(pages.Count + 1, pageGeometry) + 0.0001D;
                currentPageName = block.PageName;
                block = RelayoutTopLevelBlockForPage(block, pageGeometry).ForPagination();
            }

            double remainingHeight = ResolvePageBodyBottom(pages.Count + 1, pageGeometry) - y;
            HtmlRenderFlowBlock floatAwareBlock = block;
            bool deferredFloat = false;
            _pagedFloatStartedInRelayout = false;
            if (block.Height > remainingHeight + 0.0001D && remainingHeight > 0.0001D && !HasInternalForcedBreak(block)) {
                HtmlCssPageGeometry nextPageGeometry = _pageRules.ResolveGeometry(pages.Count + 2, block.PageName, _options);
                if (SamePageGeometry(pageGeometry, nextPageGeometry)
                    && Math.Abs(contentHeight - ResolvePageBodyContentHeight(pages.Count + 2, nextPageGeometry)) <= 0.0001D) {
                    deferredFloat = TryRelayoutBlockForDeferredFloat(
                        block, pageGeometry, remainingHeight, contentHeight, out floatAwareBlock);
                }
            }
            if (deferredFloat) block = floatAwareBlock.ForPagination();

            if (hasPageContent
                && !deferredFloat
                && !HasInternalForcedBreak(block)
                && ShouldMoveTopLevelKeepWithNext(blocks, index, block, remainingHeight, pageGeometry, pages.Count + 2)) {
                CommitPage(pages, visuals, pageGeometry, currentPageName);
                BeginPage(block.PageName);
                currentPageName = block.PageName;
                block = RelayoutTopLevelBlockForPage(block, pageGeometry).ForPagination();
                hasPageContent = false;
            }

            if (block.Height <= contentHeight
                && hasPageContent
                && !deferredFloat
                && !HasInternalForcedBreak(block)
                && y + block.Height > ResolvePageBodyBottom(pages.Count + 1, pageGeometry)
                && (block.AvoidBreakInside
                    || !StartsWithPagedColumns(block, remainingHeight)
                        && FindFragmentEnd(block, 0D, remainingHeight, fullPageHeight: contentHeight) <= 0.0001D
                        && !StartsWithParallelRegion(block, remainingHeight, contentHeight, pages.Count + 1))) {
                CommitPage(pages, visuals, pageGeometry, currentPageName);
                BeginPage(block.PageName);
                currentPageName = block.PageName;
                block = RelayoutTopLevelBlockForPage(block, pageGeometry).ForPagination();
            }

            if (TryRelayoutConstrainedOverflow(block,
                ResolvePageBodyBottom(pages.Count + 1, pageGeometry) - y, contentHeight,
                pages.Count + 1, pageGeometry, out HtmlRenderFlowBlock constrainedBlock, onlyPaintOverflow: deferredFloat || _pagedFloatStartedInRelayout))
                block = constrainedBlock.ForPagination();

            // Auto-height columns need the physical capacity even when their
            // initial balanced source box fits. Run after whole-block keep
            // decisions so the mapping starts on the page that owns the box.
            bool columnAware = false;
            while (TryRelayoutBlockForColumns(block, 0D,
                ResolvePageBodyBottom(pages.Count + 1, pageGeometry) - y, contentHeight,
                pages.Count + 1, pageGeometry, out HtmlRenderFlowBlock columnBlock)) {
                block = columnBlock.ForPagination();
                columnAware = true;
            }
            var consumedBoundaries = new HashSet<object>();
            ConsumeUnenteredPageBoundaries(block, consumedBoundaries);
            foreach (HtmlRenderForcedBreak item in block.ForcedBreaks) {
                CheckCancellation();
                ChargeLayoutOperation("leading page boundary consumption");
                if (item.Edge == HtmlRenderBreakEdge.Leading && !item.Projected && IsForcedPageBreak(item.Target))
                    consumedBoundaries.Add(item.Boundary);
            }
            if (columnAware && hasPageContent) {
                HtmlRenderForcedBreak? columnBreak = ResolveForcedBoundaryAt(block.ForcedBreaks, 0D);
                if (columnBreak != null) {
                    ApplyBreakBefore(columnBreak.Target, pages, ref visuals, ref y, ref pageGeometry, currentPageName);
                    // The retained column mapping can insert a synthetic entry
                    // break. Consume that event without swallowing a distinct
                    // empty sibling boundary at the same source position.
                    ConsumePagedForcedBreak(block, columnBreak, consumedBoundaries);
                    pageWidth = pageGeometry.Width;
                    pageHeight = pageGeometry.Height;
                    contentHeight = ResolvePageBodyContentHeight(pages.Count + 1, pageGeometry);
                    if (RequiresPageRelayout(block, pageGeometry) && block.OwnerElement != null) {
                        // Nothing of the block is on the page before, so its columns start again with the size of this page.
                        ReopenColumnRegions(block.OwnerElement);
                        block = RelayoutTopLevelBlockForPage(block, pageGeometry).ForPagination();
                        while (TryRelayoutBlockForColumns(block, 0D, ResolvePageBodyBottom(pages.Count + 1, pageGeometry) - y, contentHeight,
                            pages.Count + 1, pageGeometry, out HtmlRenderFlowBlock columnBlock)) block = columnBlock.ForPagination();
                        consumedBoundaries.Clear();
                        ConsumeUnenteredPageBoundaries(block, consumedBoundaries);
                        foreach (HtmlRenderForcedBreak item in block.ForcedBreaks)
                            if (item.Edge == HtmlRenderBreakEdge.Leading && !item.Projected && IsForcedPageBreak(item.Target)) consumedBoundaries.Add(item.Boundary);
                    }
                }
            }

            // A bottom margin that adjoins the page break is truncated, as in browsers, so a block whose content
            // fits does not open an empty page for its trailing margin alone.
            double truncatableMargin = block.HasCollapsibleMargins ? Math.Max(0D, Math.Min(block.CollapsibleMarginBottom, block.Height)) : 0D;
            if (block.Height - truncatableMargin <= ResolvePageBodyBottom(pages.Count + 1, pageGeometry) - y && !HasInternalForcedBreak(block)
                && !HasOpenParallelPageBreaks(block)) {
                AddTranslatedVisuals(visuals, block.Visuals, pageGeometry.Margins.Left, y, block);
                _rootFlowFragments.Add(new RootFlowFragment(index, 0D, block.Height, pages.Count, y));
                RecordRunningStringAssignments(block, 0D, block.Height, y);
                y += block.Height;
            } else {
                block = QualifySharedTableRepetition(block);
                double blockOffset = 0D;
                double consumedHeight = 0D;
                while (blockOffset < block.Height - 0.0001D) {
                    CheckCancellation();
                    double flexAvailable = ResolvePageBodyBottom(pages.Count + 1, pageGeometry) - y;
                    if (TryRelayoutBlockForColumns(block, blockOffset, flexAvailable, contentHeight,
                        pages.Count + 1, pageGeometry, out HtmlRenderFlowBlock columnBlock)) {
                        columnBlock = columnBlock.ForPagination();
                        CarryConsumedForcedBreaks(block, columnBlock, blockOffset, consumedBoundaries);
                        block = QualifySharedTableRepetition(columnBlock);
                        continue;
                    }
                    if (TryRelayoutBlockForParallelRegion(block, blockOffset, flexAvailable, contentHeight,
                        pages.Count + 1, pageGeometry, out HtmlRenderFlowBlock parallelBlock)) {
                        parallelBlock = parallelBlock.ForPagination();
                        CarryConsumedForcedBreaks(block, parallelBlock, blockOffset, consumedBoundaries);
                        block = QualifySharedTableRepetition(parallelBlock);
                        continue;
                    }
                    double rawAvailable = ResolvePageBodyBottom(pages.Count + 1, pageGeometry) - y;
                    rawAvailable = RoomAboveMovedRegion(block, blockOffset, rawAvailable, pages.Count + 1);
                    PagedBlockFragment? plan = PlanPagedFragment(block, blockOffset, rawAvailable, contentHeight,
                        canForceFragment: y <= ResolvePageBodyTop(pages.Count + 1, pageGeometry) + 0.0001D
                            && _pageFloatPlan.ReservedHeight(pages.Count + 1, "top") <= 0D
                            && _pageFloatPlan.ReservedHeight(pages.Count + 1, "bottom") <= 0D,
                        consumedBoundaries: consumedBoundaries, includeProjectedBoundaries: true,
                        startsPage: y <= ResolvePageBodyTop(pages.Count + 1, pageGeometry) + 0.0001D);
                    if (plan == null) {
                        CommitPage(pages, visuals, pageGeometry, currentPageName);
                        BeginPage(currentPageName);
                        continue;
                    }
                    ReportPagedFragmentLoss(block, plan);
                    HtmlRenderContinuationGroup? continuationGroup = plan.Header;
                    HtmlRenderTrailingGroup? trailingGroup = plan.Footer;
                    bool repeatContinuation = continuationGroup != null;
                    bool repeatTrailing = trailingGroup != null;
                    double continuationHeight = plan.HeaderHeight;
                    double trailingHeight = plan.FooterHeight;
                    double fragmentEnd = plan.End;
                    var fragmentVisuals = new List<HtmlRenderVisual>();

                    ReportSharedTableRepetitionLoss(block, fragmentEnd);
                    // An empty authored page owns no source paint or assignments.
                    // In particular it cannot copy a collapsed table boundary or
                    // a terminal navigation anchor from the following fragment.
                    bool consumesSource = fragmentEnd > blockOffset + 0.0001D;
                    bool placedContinuation = false, placedTrailing = false;
                    IReadOnlyList<HtmlRenderVisual> fragment = consumesSource
                        ? SliceBlockVisuals(block, blockOffset, fragmentEnd, plan, out placedContinuation, out placedTrailing)
                        : Array.Empty<HtmlRenderVisual>();
                    if (repeatContinuation) {
                        if (!placedContinuation) foreach (HtmlRenderVisual visual in continuationGroup!.Visuals) {
                            fragmentVisuals.Add(visual.Translate(0D, y + plan.EdgesAbove, fragmentVisuals.Count));
                        }
                        y += continuationHeight;
                    }
                    y += plan.EdgesAbove;

                    foreach (HtmlRenderVisual visual in fragment) {
                        fragmentVisuals.Add(visual.Translate(0D, y, fragmentVisuals.Count));
                    }
                    if (consumesSource) RecordRunningStringAssignments(block, blockOffset, fragmentEnd, y);
                    _rootFlowFragments.Add(new RootFlowFragment(index, consumedHeight + blockOffset, consumedHeight + fragmentEnd, pages.Count, y));
                    y += fragmentEnd - blockOffset;
                    blockOffset = fragmentEnd;
                    bool finishedTableFooter = false;
                    if (repeatTrailing) {
                        if (!placedTrailing) foreach (HtmlRenderVisual visual in trailingGroup!.Visuals) {
                            fragmentVisuals.Add(visual.Translate(0D, y, fragmentVisuals.Count));
                        }
                        y += trailingHeight;
                        if (blockOffset >= trailingGroup!.ContentEndsAt - 0.0001D) {
                            AppendAnchorsBelowFooter(block, trailingGroup, fragmentVisuals, y);
                            _rootFlowFragments.Add(new RootFlowFragment(index, consumedHeight + blockOffset, consumedHeight + trailingGroup.SourceEndsAt,
                                pages.Count, y - trailingGroup.SourceEndsAt + blockOffset));
                            blockOffset = trailingGroup.SourceEndsAt;
                            finishedTableFooter = true;
                        }
                    }

                    AddTranslatedVisuals(visuals, repeatContinuation && !placedContinuation || repeatTrailing && !placedTrailing
                        ? OrderRepeatedTableFragmentPaint(fragmentVisuals) : fragmentVisuals,
                        pageGeometry.Margins.Left, 0D, block);

                    if (blockOffset < block.Height - 0.0001D) {
                        // An end-of-block marker is consumed only if the
                        // fragment actually advances to a following page.
                        HtmlRenderForcedBreak? authoredBreak = plan.AuthoredBreak;
                        if (authoredBreak != null) ConsumePagedForcedBreak(block, authoredBreak, consumedBoundaries);
                        if (finishedTableFooter && authoredBreak == null) {
                            // A final footer advances from its body end to its
                            // source end. A following boundary skipped by that
                            // jump must be consumed with this transition.
                            ChargeLayoutOperations(2L * block.ForcedBreaks.Count, "completed table footer boundary cursor");
                            if (TryGetNextForcedBreak(block.ForcedBreaks, blockOffset, out HtmlRenderForcedBreak? footerBreak,
                                consumedBoundaries, includeProjectedBoundaries: true)
                                && footerBreak!.Offset <= blockOffset + 0.0001D) authoredBreak = footerBreak;
                        }
                        if (authoredBreak == null && !finishedTableFooter
                            && TryGetNextForcedBreak(block.ForcedBreaks, blockOffset, out HtmlRenderForcedBreak? gapBreak, out int inspectedGapBreaks,
                                consumedBoundaries, includeProjectedBoundaries: true)
                            && gapBreak!.GapBefore > 0D && blockOffset >= gapBreak.Offset - gapBreak.GapBefore - 0.0001D) {
                            // The page ends in the gap before a forced break, so this page change is that break.
                            ChargeLayoutOperations(inspectedGapBreaks, "page gap boundary cursor");
                            blockOffset = gapBreak.Offset;
                            authoredBreak = gapBreak;
                        }
                        // A wrapper can contain content after the completed table.
                        // Let that content use the space after its final footer.
                        if (finishedTableFooter
                            && authoredBreak == null
                            && string.Equals(ResolvePageNameAt(block.ForcedBreaks, blockOffset, currentPageName), currentPageName, StringComparison.Ordinal)
                            && y < ResolvePageBodyBottom(pages.Count + 1, pageGeometry) - 0.0001D) continue;
                        if (authoredBreak != null && plan.AuthoredBreak == null)
                            ConsumePagedForcedBreak(block, authoredBreak, consumedBoundaries);
                        HtmlInlineBreakProgress? continuationProgress = ResolveInlineContinuationProgress(block, blockOffset);
                        string? nextPageName = authoredBreak is { ChangesPageName: true } namedBreak
                            ? namedBreak.PageName
                            : ResolvePageNameAt(block.ForcedBreaks, blockOffset, currentPageName, authoredBreak?.Boundary);
                        ExtendPagedBodyBackgroundThroughFragmentSlack(block, pageGeometry, visuals, y);
                        CommitPage(pages, visuals, pageGeometry, currentPageName);
                        BeginPage(nextPageName);
                        currentPageName = nextPageName;
                        pageWidth = pageGeometry.Width;
                        pageHeight = pageGeometry.Height;
                        contentHeight = ResolvePageBodyContentHeight(pages.Count + 1, pageGeometry);
                        HtmlPageBreakTarget internalBreak = authoredBreak?.Target
                            ?? ResolveForcedBreakAt(block.ForcedBreaks, blockOffset);
                        if (internalBreak != HtmlPageBreakTarget.None) {
                            EnsurePageSide(internalBreak, pages, ref visuals, ref y, ref pageGeometry, currentPageName);
                            pageWidth = pageGeometry.Width;
                            pageHeight = pageGeometry.Height;
                            contentHeight = ResolvePageBodyContentHeight(pages.Count + 1, pageGeometry);
                        }
                        bool needsRelayout = RequiresPageRelayout(block, pageGeometry);
                        if (needsRelayout && continuationProgress.HasValue && CutsBoxBesideText(block, blockOffset)) continuationProgress = null;
                        if (needsRelayout && !KeepsColumnsOnPage(block, pageGeometry, continuationProgress?.OwnerElement)) {
                            if (continuationProgress.HasValue) ReopenColumnRegionsFrom(block.OwnerElement, continuationProgress.Value.OwnerElement);
                            if (continuationProgress.HasValue
                                && TryRelayoutInlineContinuation(block, pageGeometry, continuationProgress.Value, consumedHeight + blockOffset, out HtmlRenderFlowBlock reflowed)) {
                                _pageContinuation = (block.OwnerElement, pageGeometry, continuationProgress.Value, consumedHeight + blockOffset);
                                block = QualifySharedTableRepetition(reflowed.ForPagination());
                                consumedHeight += blockOffset;
                                blockOffset = 0D;
                            } else {
                                ReportPageContinuationReflowPending(block, pageGeometry);
                            }
                        } else if (internalBreak == HtmlPageBreakTarget.None) {
                            blockOffset = SkipUnpaintedLeadingMarginAtPageStart(block, blockOffset);
                        }
                    }
                }
            }

            // An empty final sibling can start at the exact end of the root.
            // Its entry still needs a page. An exit alone has no following box.
            bool lastBlock = index == blocks.Count - 1;
            HtmlRenderForcedBreak? finalEntry = lastBlock && block.Height > 0.0001D
                ? block.ForcedBreaks.LastOrDefault(item => item.Edge == HtmlRenderBreakEdge.Interior
                    && !item.IsAfter && !item.Projected && IsForcedPageBreak(item.Target)
                    && !consumedBoundaries.Contains(item.Boundary)
                    && Math.Abs(item.Offset - block.Height) <= 0.0001D)
                : null;
            HtmlPageBreakTarget breakAfter = lastBlock ? HtmlPageBreakTarget.None : ResolveRootBreakAfter(block);
            if (finalEntry != null) {
                // A sibling exit can require a side on this same boundary.
                // The empty box's own exit has a different identity.
                var entries = HtmlRenderForcedBreakBoundaryIndex.Of(block.ForcedBreaks, finalEntry.Boundary, out int inspected);
                finalEntry = FoldForcedPageBoundary(block.ForcedBreaks, entries[0], block.ForcedBreaks.Count, out int folded);
                ChargeLayoutOperations((long)inspected + folded, "terminal page boundary");
                breakAfter = finalEntry.Target;
            }
            if (breakAfter != HtmlPageBreakTarget.None) {
                // Resolve both sides of this sibling boundary before inserting
                // parity pages. A following Left must not inherit blank pages
                // already inserted for the preceding sibling's Right.
                if (!lastBlock) breakAfter = CombineForcedPageTargets(breakAfter, ResolveRootBreakBefore(blocks[index + 1]));
                CommitPage(pages, visuals, pageGeometry, currentPageName);
                if (finalEntry is { ChangesPageName: true }) currentPageName = finalEntry.PageName;
                BeginPage(currentPageName);
                EnsurePageSide(breakAfter, pages, ref visuals, ref y, ref pageGeometry, currentPageName);
                pageWidth = pageGeometry.Width;
                pageHeight = pageGeometry.Height;
                contentHeight = ResolvePageBodyContentHeight(pages.Count + 1, pageGeometry);
            }
        }

        CommitPage(pages, visuals, pageGeometry, currentPageName);
        while (pages.Count < Math.Max(_footnotePlan.MaximumPageNumber, _pageFloatPlan.MaximumPageNumber)) {
            BeginPage(currentPageName);
            CommitPage(pages, visuals, pageGeometry, currentPageName);
        }
        int flowPageCount = pages.Count;
        PlacePositionedBoxes(pages, blocks);
        IReadOnlyList<HtmlRenderPage> finished = ProjectRelativePagedPaint(pages);
        finished = _options.FlowPlacement is { } placement
            ? CompleteFlowPlacement(placement, finished, flowPageCount, y) : ApplyPageMarginContent(finished);
        ReportColumnsOutsidePages(finished);
        // Print fitting may lay the pages out again, so it draws their effects once it knows that they are final.
        if (!CapturePrintLayoutBoxes) finished = ProjectPaintEffects(finished);
        finished = CompleteBoxDecorations(finished);
        return new HtmlRenderDocument(HtmlRenderMode.Paged, finished, _diagnostics, _fonts, _metadata, _bookmarkDefinitions);
    }

}
