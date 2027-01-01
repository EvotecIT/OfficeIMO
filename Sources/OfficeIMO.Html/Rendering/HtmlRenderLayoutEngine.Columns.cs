using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private bool HasMultiColumnLayout(HtmlRenderBoxStyle style) => style.ColumnCount.HasValue || style.ColumnWidth.HasValue;

    private bool TryLayoutMultiColumnContainer(
        IElement element,
        double containingWidth,
        HtmlRenderBoxStyle style,
        int depth,
        out HtmlRenderFlowBlock block,
        IElement? continuationTarget = null,
        int continuationLogicalCharacters = 0) {
        block = null!;
        if (!HasMultiColumnLayout(style)) return false;
        string source = HtmlRenderStyleResolver.DescribeSource(element);
        double availableWidth = Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight);
        double consumedHeight = ResumeColumnHeight(element, continuationTarget, continuationLogicalCharacters, ref style);
        double boxWidth = ResolveBoxWidth(availableWidth, style);
        double contentWidth = Math.Max(1D, boxWidth - style.HorizontalInsets);
        double gap = style.ColumnGapWasSpecified ? style.ColumnGap : style.Font.Size;
        int requestedCount = ResolveRequestedColumnCount(style, contentWidth, gap);
        EnsureMultiColumnLimit(requestedCount);
        double columnWidth = Math.Max(0.01D, (contentWidth - gap * Math.Max(0, requestedCount - 1)) / requestedCount);
        IElement? outerFlow = _columnFlowOwner;
        _columnFlowOwner = null;
        bool spanning;
        try {
            spanning = TryLayoutSpanningMultiColumnContainer(
                element,
                containingWidth,
                style,
                depth,
                boxWidth,
                contentWidth,
                columnWidth,
                gap,
                requestedCount,
                source,
                continuationTarget,
                continuationLogicalCharacters,
                consumedHeight,
                out block);
        } finally {
            _columnFlowOwner = outerFlow;
        }
        if (spanning) return true;
        using IDisposable sourceFlow = EnterColumnSourceFlow();
        double? declaredHeight = ResolveDeclaredColumnContentHeight(style);
        double? maximumHeight = style.MaxHeight.HasValue
            ? Math.Max(0.01D, Math.Max(style.MaxHeight.Value, style.MinHeight ?? 0D)
                - (style.BorderBox ? style.VerticalInsets : 0D)) : null;
        // A maximum alone lets the column shrink. Prefer sibling boundaries
        // unless an empty block would overflow even a fresh column.
        if (style.ColumnFill == "auto" && (style.ExplicitHeight ?? style.MaxHeight) > 0D)
            _emptyColumnBreakThreshold = declaredHeight.HasValue ? 0D : maximumHeight;
        bool pagedColumnRegion = CanPaginateColumnRegion(element, style);
        bool nested = RegisterNestedColumns(element, style);
        // The unbroken content comes first, because its height decides what continues in another column.
        ForgetNestedColumnFlows(element);
        IReadOnlyList<HtmlRenderFlowBlock> children = LayoutKeptColumnChildren(
            element, columnWidth, style, depth, continuationTarget, continuationLogicalCharacters);
        ColumnFlowBreaks flowBreaks = ResolveColumnFlowBreaks(children);
        bool pageBreaks = RegisterColumnPageBreaks(element, flowBreaks, pagedColumnRegion || nested);
        if (_columnContentDepth > 0 && !nested && flowBreaks.Forced.Any(boundary => boundary.Column))
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.MultiColumnValueUnsupported,
                "Column breaks inside these columns are placed without the columns around them.",
                OfficeDiagnosticSeverity.Warning, source, "column breaks in nested columns");
        double naturalHeight = children.Sum(child => child.Height);
        double targetHeight;
        if (style.ColumnFill == "auto") {
            // Without a block-size constraint, sequential filling has no
            // reason to advance to another column. Measure at column width;
            // physical page bands can still supply a smaller capacity below.
            targetHeight = declaredHeight ?? Math.Max(0.01D,
                ResolveBoxHeight(ResolveNaturalColumnRunHeight(children), boxWidth, style) - style.VerticalInsets);
        } else {
            // Another layout for the page places the same content, so the search is not repeated.
            var content = (columnWidth, requestedCount, children.Count, naturalHeight, ColumnPageSize);
            if (!_balancedColumnHeights.TryGetValue(element, out var known) || known.Content != content) {
                // The parts of a float below its column breaks take columns of their own.
                (int floatColumns, double floatHeight) = ColumnFloatNeeds(element);
                _balancedColumnHeights[element] = known = (content, Math.Max(floatHeight,
                    ResolveBalancedColumnHeight(children, Math.Max(1, requestedCount - floatColumns), element, columnWidth)));
            }
            double balanced = known.Height;
            targetHeight = declaredHeight.HasValue ? Math.Min(declaredHeight.Value, balanced) : balanced;
            if (maximumHeight.HasValue) targetHeight = Math.Min(targetHeight, maximumHeight.Value);
        }
        targetHeight = Math.Max(0.01D, targetHeight);

        ColumnPageBands? pageBands = pagedColumnRegion
            ? ResolveColumnPageBands(element, contentWidth, declaredHeight, requestedCount)
            : nested && _nestedColumnFlows.TryGetValue(element, out NestedColumnFlow? outerColumns)
                ? new ColumnPageBands(this, outerColumns, requestedCount) : null;
        // Balanced columns that end on this page keep their layout.
        if (style.ColumnFill != "auto" && pageBands != null && !pageBreaks && targetHeight <= pageBands.FirstHeight + 0.0001D) pageBands = null;
        bool hadPhysicalColumnBands = pageBands != null;
        // The margin above a box that starts a page after a natural break was cut off with the page before.
        bool resumesAfterCut = continuationTarget != null && flowBreaks.PageBreakBefore == HtmlPageBreakTarget.None;
        MultiColumnPlan BuildPlan() => ResolveColumnReservedLayout(element, children,
            BuildMultiColumnPlan(children, targetHeight, _options.MaxColumns, throwOnLimit: true, pageBands: pageBands,
                balanceVisibleOverflow: style.ColumnFill != "auto", resumesAfterCut: resumesAfterCut), columnWidth, targetHeight, pageBands, resumesAfterCut);
        MultiColumnPlan plan = BuildPlan();
        if (pageBands != null && pageBands.StartsBelowPageTop
            && plan.Fragments.FirstOrDefault(fragment => fragment.End > fragment.Start + 0.0001D) is { } first
            && first.Column >= requestedCount) {
            // No source content can start in either partial column. Move the
            // complete box, including its authored height, to the fresh page.
            pageBands.DeferFirstBand();
            plan = BuildPlan();
        }
        if (pageBands != null && style.ColumnFill != "auto")
            plan = BalanceLastColumnBand(children, plan, pageBands, requestedCount, BuildPlan);
        if (_nestedColumnRegions.ContainsKey(element)) {
            plan = FitNestedColumns(element, plan, requestedCount, style.ColumnFill != "auto" && !declaredHeight.HasValue && !maximumHeight.HasValue,
                children, targetHeight, pageBands, () => BuildColumnChildren(element, columnWidth, style, depth, continuationTarget, continuationLogicalCharacters),
                (blocks, height) => {
                    children = blocks;
                    targetHeight = height;
                    return BuildPlan();
                },
                current => BalanceLastColumnBand(children, current, pageBands!, requestedCount, BuildPlan));
            ReportColumnFloatLosses(element);
        }
        if (pageBands != null)
            plan = ProjectMultiColumnPaintOverflow(plan, targetHeight, pageBands);
        pageBands?.ValidateExtent(declaredHeight ?? 0D);
        if (pageBands == null && (hadPhysicalColumnBands || declaredHeight.HasValue || style.ColumnFill != "auto"))
            plan = ProjectMultiColumnPaintOverflow(plan, targetHeight, pageBands);
        if (pageBands != null && _columnPaginationAttempt is { } attempt
            && ReferenceEquals(attempt.Element, element)) attempt.Context = pageBands.Context;
        EnsureMultiColumnLimit(plan.ColumnCount, pageBands);
        double minimumColumnBoxExtent = pageBands?.MinimumBoxExtent(plan.ColumnCount) ?? 0D;
        IReadOnlyList<double> columnPageBreaks = Array.Empty<double>();
        HtmlInlineBreakProgress[] pageProgress = ResolveColumnPageProgress(plan, pageBands, children).ToArray();
        RecordColumnPageStarts(element, style, pageProgress, consumedHeight);
        // Notes and edge figures own a source-preserving physical continuation
        // contract. Ordinary short-box inline overflow must not clip their
        // reserved fragments or navigation outside the exported page.
        bool reservedColumnContent = _footnoteEntries.Values.Any(entry => ContainsElementOrSelf(element, entry.Element))
            || _columnEdgeFloatEntries.Values.Any(entry => ReferenceEquals(entry.Owner, element));
        bool shortDefiniteColumns = declaredHeight.HasValue && pageBands == null && !reservedColumnContent
            && declaredHeight.Value < _activePageGeometry.ContentHeight - 0.0001D;
        if (pageBands != null || style.OverflowX == "visible" && style.OverflowY == "visible" && !shortDefiniteColumns) {
            plan = ResolvePagedColumnOverflow(plan, requestedCount, targetHeight, out columnPageBreaks, pageBands);
        }
        double contentHeight = pageBands != null
            ? Math.Max(minimumColumnBoxExtent, Math.Max(declaredHeight ?? 0D, plan.UsedHeight))
            : columnPageBreaks.Count > 0
                ? Math.Max(declaredHeight ?? targetHeight, plan.UsedHeight)
                : declaredHeight ?? (style.ColumnFill == "auto" && !(maximumHeight.HasValue && naturalHeight > maximumHeight.Value)
                    ? plan.UsedHeight : Math.Max(targetHeight, plan.UsedHeight));
        double boxHeight = ResolveBoxHeight(contentHeight, boxWidth, style);
        if (columnPageBreaks.Count > 0 && (reservedColumnContent || style.IntrinsicColumnHeightAllocation))
            boxHeight = Math.Max(boxHeight, contentHeight + style.VerticalInsets);
        double outerHeight = Math.Max(0.01D, style.MarginTop + boxHeight + style.MarginBottom);
        var visuals = new List<HtmlRenderVisual>();
        double contentY = style.MarginTop + style.BorderTopWidth + style.PaddingTop;
        var positionedRunningStringAssignments = new List<HtmlCssRunningStringAssignment>();
        AddDividedBoxPaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element);
        AppendColumnsPositionedVisuals(element, style, boxWidth, boxHeight, PositionedPaintBand.Negative, visuals, positionedRunningStringAssignments);
        double contentX = style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft;
        AddColumnRuleVisuals(visuals, style, contentX, contentY, columnWidth, gap,
            plan.PaintColumnCount, contentHeight, source, plan.RuleBands);
        foreach (MultiColumnFragment fragment in plan.PaintFragments) {
            double x = contentX + fragment.Column * (columnWidth + gap) + fragment.X;
            double y = contentY + fragment.Y;
            IReadOnlyList<HtmlRenderVisual> fragmentVisuals = SliceColumnFragmentVisuals(fragment);
            foreach (HtmlRenderVisual visual in fragmentVisuals) {
                visuals.Add(PlaceColumnVisual(fragment, requestedCount, visual.Translate(x, y, visuals.Count)));
            }
        }
        AppendColumnsPositionedVisuals(element, style, boxWidth, boxHeight, PositionedPaintBand.NonNegative, visuals, positionedRunningStringAssignments);
        AddDividedBoxOutlinePaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element);

        double pagedPaintExtent = _options.Mode == HtmlRenderMode.Paged && style.OverflowY == "visible"
            ? Math.Max(outerHeight, contentY + plan.PaintExtent) : outerHeight;
        IReadOnlyList<double> breakOffsets = ResolveMultiColumnBreakOffsets(plan, contentY, pagedPaintExtent);

        block = new HtmlRenderFlowBlock(
            containingWidth,
            outerHeight,
            visuals,
            CombineForcedPageTargets(style.BreakBefore, continuationTarget == null ? flowBreaks.PageBreakBefore : HtmlPageBreakTarget.None),
            CombineForcedPageTargets(flowBreaks.PageBreakAfter, style.BreakAfter) is var after && after != HtmlPageBreakTarget.None ? after : style.BreakAfter,
            style.AvoidBreakInside,
            source,
            breakOffsets,
            lineBreakGroups: EnumerateMultiColumnLineBreakGroups(plan, contentY),
            pageName: style.PageName,
            pagedPaintExtent: pagedPaintExtent,
            inlineBreakProgress: pageProgress.Select(item => item.Translate(contentY)),
            supportsInlineContinuationReflow: pageProgress.Length > 0,
            forcedBreaks: columnPageBreaks.Select(offset => new HtmlRenderForcedBreak(contentY + offset, pageBands?.Nested != null ? HtmlPageBreakTarget.Column : HtmlPageBreakTarget.Page)),
            avoidBreakRanges: ResolveColumnReservationKeepRanges(element, columnPageBreaks, contentY, contentHeight)
                .Concat(EnumerateMultiColumnAvoidBreakRanges(plan, contentY)),
            runningStringAssignments: EnumerateMultiColumnRunningStringAssignments(plan, contentY)
                .Concat(positionedRunningStringAssignments)
                .OrderBy(assignment => assignment.OrderOffset),
            safeBreakRanges: ConstrainParallelPaintBreakRanges(
                ResolveMultiColumnSafeBreakRanges(plan)
                    .Concat(pageBands != null && contentHeight > plan.UsedHeight
                        ? new[] { new HtmlRenderBreakRange(plan.UsedHeight, contentHeight) }
                        : Array.Empty<HtmlRenderBreakRange>())
                    .Select(range => range.Translate(contentY)).ToArray(), visuals));
        // Containers that keep the height from before the pages still need room for everything the pages show.
        if (pageBands is { Nested: null } && !pageBreaks) block.UnfragmentedHeight = Math.Max(outerHeight, pageBands.Context.UnfragmentedHeight);
        if (pagedColumnRegion && style.ColumnFill != "auto" && children.FirstOrDefault(child => child.Height > 0.0001D) is { } firstChild)
            block.FirstColumnContentExtent = contentY + Math.Max(
                FirstKeptContentExtent(firstChild, HtmlFragmentationScope.Column), FirstKeptContentExtent(firstChild));
        block = ApplyColumnSourceOpacity(block);
        if (pagedColumnRegion) RegisterPagedColumnRegion(element, block, containingWidth, style, depth);
        if (nested && pageBands == null) _nestedColumnHeights[element] = contentHeight;
        return true;
    }

    /// <summary>
    /// Records which content starts each page, so that the columns can go on from there with new lines when the page has
    /// another size.
    /// </summary>
    private IEnumerable<HtmlInlineBreakProgress> ResolveColumnPageProgress(MultiColumnPlan plan, ColumnPageBands? pageBands,
        IReadOnlyList<HtmlRenderFlowBlock> children, bool includesStart = false, int? part = null) {
        if (pageBands == null) yield break;
        var content = new HashSet<HtmlRenderFlowBlock>(children);
        int last = includesStart || pageBands.DeferredFirstBand ? -1 : 0;
        foreach (MultiColumnFragment fragment in plan.Fragments) {
            CheckCancellation();
            ChargeLayoutOperation("column page progress");
            int band = pageBands.BandForColumn(fragment.Column);
            if (band <= last || fragment.End <= fragment.Start + 0.0001D || !content.Contains(fragment.Block)) continue;
            last = band;
            if (ContinuesColumnFigures(plan, pageBands, band)) continue;
            if (FindColumnProgress(fragment.Block, fragment.Start) is { } progress) {
                if (part.HasValue) progress = progress.InColumnPart(part.Value);
                RecordContainingHeights(fragment.Block, fragment.Start, progress);
                yield return new HtmlInlineBreakProgress(pageBands.Start(band), progress.LogicalCharacters, progress.OwnerElement, progress.IsBlockEntry, columnPart: progress.ColumnPart);
            }
        }
    }

    private HtmlInlineBreakProgress? FindColumnProgress(HtmlRenderFlowBlock block, double start) {
        if (start <= 0.0001D || block.HasCollapsibleMargins && start <= block.CollapsibleMarginTop - block.LeadingFlowAdjustment + 0.0001D)
            return block.OwnerElement == null ? null : new HtmlInlineBreakProgress(0D, 0, block.OwnerElement, isBlockEntry: true);
        HtmlInlineBreakProgress? found = null;
        foreach (HtmlInlineBreakProgress item in HtmlRenderFragmentIndex.InlineBreakProgress(block, start)) {
            ChargeLayoutOperation("column page progress");
            // The cut can lie below the margin of the box that starts the page.
            bool starts = Math.Abs(item.Offset - start) <= 0.0001D
                || item.IsBlockEntry && item.Offset < start && item.Offset + item.PageStartDiscardableMargin >= start - 0.0001D;
            if (starts && !item.IsBlockExit && !item.IsFlexGap && item.OwnerElement != null) found = item;
        }
        return found;
    }

    private int ResolveRequestedColumnCount(HtmlRenderBoxStyle style, double contentWidth, double gap) {
        int count = style.ColumnCount ?? _options.MaxColumns;
        if (style.ColumnWidth.HasValue) {
            int fitting = Math.Max(1, (int)Math.Floor((contentWidth + gap) / (style.ColumnWidth.Value + gap)));
            count = style.ColumnCount.HasValue ? Math.Min(count, fitting) : fitting;
        }
        return Math.Max(1, count);
    }

    private bool HasBlockSizeContainment(IElement element) {
        if (!_computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? computed)) return false;
        string contain = computed.GetValue("contain");
        return !string.IsNullOrWhiteSpace(contain) && HtmlRenderCssValues.SplitWhitespace(contain).Any(token =>
            token.Equals("size", StringComparison.OrdinalIgnoreCase) || token.Equals("strict", StringComparison.OrdinalIgnoreCase));
    }

    private static double? ResolveDeclaredColumnContentHeight(HtmlRenderBoxStyle style) {
        if (!style.ExplicitHeight.HasValue) return null;
        double boxHeight = ResolveBoxHeight(0D, 0D, style);
        return Math.Max(0.01D, boxHeight - style.VerticalInsets);
    }

    private double ResolveBalancedColumnHeight(IReadOnlyList<HtmlRenderFlowBlock> blocks, int requestedCount,
        IElement? owner = null, double width = 0D) {
        ColumnEdgeFloatEntry[] floats = ResolveColumnEdgeFloatEntries(owner, blocks);
        double totalHeight = blocks.Sum(block => block.Height) + floats.Sum(e => e.Body.Height);
        double upper = Math.Max(0.01D, ResolveNaturalColumnRunHeight(blocks) + floats.Sum(entry => entry.Body.Height));
        double overflow = 0D;
        foreach (HtmlRenderFlowBlock block in blocks)
            overflow = Math.Max(overflow, ResolveColumnInFlowExtent(block) - block.Height);
        IReadOnlyList<(HtmlRenderFlowBlock Block, double Extent)> positioned = ResolveContinuedColumnBoxes(blocks);
        foreach ((_, double extent) in positioned) overflow = Math.Max(overflow, extent - totalHeight);
        upper += overflow;
        double lower = Math.Max(0.01D, Math.Min(upper, totalHeight / requestedCount));
        int fittingColumnCount = Math.Max(requestedCount,
            BuildMultiColumnPlan(blocks, upper, _options.MaxColumns, throwOnLimit: true,
                balanceVisibleOverflow: true).ColumnCount);
        if (floats.Length > 0) {
            MultiColumnPlan initial = BuildMultiColumnPlan(blocks, Math.Max(0.01D, upper), _options.MaxColumns, throwOnLimit: true);
            foreach (ColumnEdgeFloatEntry entry in floats) {
                FindColumnFloatAnchor(initial, entry.Anchor, upper, out double anchorHeight);
                lower = Math.Max(lower, entry.Body.Height + anchorHeight + 0.01D);
            }
            upper = Math.Max(upper, lower);
        }
        if (totalHeight <= 0.01D || requestedCount <= 1) return Math.Max(0.01D, upper);
        for (int iteration = 0; iteration < 24; iteration++) {
            double candidate = (lower + upper) / 2D;
            MultiColumnPlan plan = BuildMultiColumnPlan(blocks, candidate, fittingColumnCount, throwOnLimit: false,
                balanceVisibleOverflow: true);
            if (floats.Length > 0) {
                try {
                    plan = BuildMultiColumnPlan(blocks, candidate, _options.MaxColumns, throwOnLimit: true);
                    plan = ResolveColumnReservedLayout(owner!, blocks, plan, width, candidate);
                } catch (OfficeLimitExceededException error) when (error.Owner == OfficeLimitOwners.Html && error.Code == HtmlRenderDiagnosticCodes.MultiColumnLimitExceeded) {
                    // An infeasible height is a search result, not a failure of
                    // the final layout. Other resource/cancellation limits still
                    // propagate, and the final plan enforces the column limit.
                    lower = candidate;
                    continue;
                }
            }
            bool fits = plan.ColumnCount <= fittingColumnCount && plan.BalanceExtent <= candidate + 0.0001D
                && FitsContinuedColumnBoxes(plan, positioned, candidate, fittingColumnCount, null);
            if (fits) upper = candidate;
            else lower = candidate;
        }
        return upper;
    }

    private MultiColumnPlan BuildMultiColumnPlan(
        IReadOnlyList<HtmlRenderFlowBlock> blocks,
        double targetHeight,
        int maximumGeneratedColumns,
        bool throwOnLimit,
        ColumnNotePlan? notes = null, ColumnEdgeFloatPlan? floats = null, ColumnPageBands? pageBands = null,
        bool balanceVisibleOverflow = false, int initialColumn = 0, double? initialY = null, int firstBlock = 0, bool resumesAfterCut = false) {
        var fragments = new List<MultiColumnFragment>();
        // Every page has its own set of columns, and the page limit bounds these.
        if (pageBands != null) maximumGeneratedColumns = int.MaxValue;
        ColumnFlowBreaks source = ResolveColumnFlowBreaks(blocks);
        int forcedIndex = 0;
        double childSourceStart = 0D;
        for (int index = 0; index < firstBlock; index++) childSourceStart += blocks[index].Height;
        bool pendingNaturalAdvance = false;
        int column = initialColumn;
        // The first column and one after a forced break keep the margin above their first box.
        int forcedColumn = resumesAfterCut ? initialColumn - 1 : initialColumn;
        double y = initialY ?? floats?.Top(column) ?? 0D;
        double usedHeight = 0D;
        double balanceExtent = 0D;
        HtmlRenderFlowBlock? current = null;
        for (int childIndex = firstBlock; childIndex < blocks.Count; childIndex++) {
            HtmlRenderFlowBlock child = current = blocks[childIndex];
            double childContentExtent = balanceVisibleOverflow ? ResolveColumnInFlowExtent(child) : child.Height;
            bool forcedAdvance = ApplyForcedColumnBoundaries(childSourceStart, childIndex);
            if (pendingNaturalAdvance && !forcedAdvance) {
                column++;
                y = floats?.Top(column) ?? 0D;
            }
            pendingNaturalAdvance = false;
            if (column + 1 > maximumGeneratedColumns) {
                if (throwOnLimit) EnsureMultiColumnLimit(column + 1, pageBands);
                return new MultiColumnPlan(fragments, column + 1, usedHeight);
            }
            if (child.Height <= 0.0001D) {
                // Zero-advance figure anchors still participate in column
                // ownership; dropping their blocks loses the reservation owner.
                EnsureMultiColumnLimit(column + 1, pageBands);
                fragments.Add(new MultiColumnFragment(child, 0D, 0D, column, y));
                continue;
            }
            double start = 0D;
            bool withoutEdges = false, withoutHeader = false;
            while (start < child.Height - 0.0001D) {
                CheckCancellation();
                ChargeLayoutOperation("column body fragmentation");
                ApplyForcedColumnBoundaries(childSourceStart + start, childIndex);
                if (column + 1 > maximumGeneratedColumns) {
                    if (throwOnLimit) EnsureMultiColumnLimit(column + 1, pageBands);
                    return new MultiColumnPlan(fragments, column + 1, usedHeight);
                }
                if (start <= 0.0001D && column > forcedColumn && y <= (floats?.Top(column) ?? 0D) + 0.0001D)
                    start = SkipMarginAboveColumn(child);
                double columnHeight = pageBands?.Height(column) ?? targetHeight;
                double freshHeight = pageBands?.FreshHeightForColumn(column) ?? targetHeight;
                double available = columnHeight - (notes?.Reserved(column) ?? 0D) - (floats?.Bottom(column) ?? 0D) - y;
                double remaining = child.Height - start;
                if (available <= 0.0001D) {
                    if (column + 2 > maximumGeneratedColumns) {
                        if (throwOnLimit) EnsureMultiColumnLimit(column + 2, pageBands);
                        return new MultiColumnPlan(fragments, column + 2, usedHeight);
                    }
                    column++;
                    y = floats?.Top(column) ?? 0D;
                    continue;
                }

                // A box that may be divided between columns but not between pages needs the rest of this page.
                if (start <= 0.0001D && pageBands != null && child.AvoidBreakInsideScope == HtmlFragmentationScope.Page
                    && pageBands.MovesToNextPage(column, y > (floats?.Top(column) ?? 0D) + 0.0001D, available, remaining)) {
                    column = pageBands.NextPageColumn(column);
                    y = floats?.Top(column) ?? 0D;
                    continue;
                }

                // Cloned boxes repeat their edges in each column that has room for more than these.
                DividedBoxes? boxes = withoutEdges ? null : source.ClonedBoxes[childIndex];
                double edgesAbove = start > 0.0001D ? boxes?.Above(start) ?? 0D : 0D;
                if (edgesAbove + (boxes?.Below(start) ?? 0D) >= available - 0.0001D) {
                    boxes = null;
                    edgesAbove = 0D;
                }
                // Tables repeat their header at the top of each column in which their rows continue.
                HtmlRenderFlowBlock? repeatedTables = source.RepeatedTables(childIndex, QualifySharedTableRepetition);
                HtmlRenderContinuationGroup? header = withoutHeader ? null : FindColumnTableHeader(repeatedTables, start, ColumnHeightAt);
                if (header != null) {
                    if (edgesAbove + header.Height >= available - 0.0001D) header = null;
                    else edgesAbove += header.Height;
                }
                y += edgesAbove;
                available -= edgesAbove;
                double childStart = childSourceStart;
                Func<double, double>? edgesBelow = boxes == null ? null : offset => boxes.BelowContent(offset - childStart);
                double sourceStart = childSourceStart + start;
                double maximumEnd = childSourceStart + child.Height;
                double nextForced = NextForcedColumnBoundary();
                bool forcedEnd = nextForced <= maximumEnd + 0.0001D
                    && nextForced + (boxes?.Below(nextForced - childStart) ?? 0D) <= sourceStart + available + 0.0001D;
                bool freshColumn = y - edgesAbove <= (floats?.Top(column) ?? 0D) + 0.0001D
                    && columnHeight >= freshHeight - 0.0001D;
                if (balanceVisibleOverflow && !forcedEnd && !freshColumn && start <= 0.0001D
                    && remaining <= available + 0.0001D && childContentExtent > available + 0.0001D
                    && childContentExtent <= freshHeight + 0.0001D) {
                    // A finite box can advance less than its visible in-flow
                    // contents. Balance those contents in a fresh column, but
                    // retain the authored box advance for following flow.
                    if (column + 2 > maximumGeneratedColumns) {
                        if (throwOnLimit) EnsureMultiColumnLimit(column + 2, pageBands);
                        return new MultiColumnPlan(fragments, column + 2, usedHeight);
                    }
                    column++;
                    y = floats?.Top(column) ?? 0D;
                    continue;
                }
                // The next column after the last one of a page is on the next page.
                bool endsPage = pageBands?.EndsPage(column) == true;
                double end;
                // The margin below an unbreakable box ends with the column.
                double truncated = child.HasCollapsibleMargins && start <= 0.0001D && remaining > available + 0.0001D
                    && (child.AvoidBreakInsideScope & HtmlFragmentationScope.Column) != 0
                    && (childIndex + 1 == blocks.Count
                        || (ResolveAvoidBreakBetweenScope(child, blocks[childIndex + 1]) & HtmlFragmentationScope.Column) == 0)
                        ? child.CollapsibleMarginBottom : 0D;
                if (forcedEnd) {
                    // A forced class-A boundary takes precedence over keeps and
                    // paragraph constraints. It must be consumed even when the
                    // remainder would otherwise fit this column whole.
                    end = nextForced - childSourceStart;
                } else if (remaining <= available + 0.0001D
                    && !ColumnKeepRequiresBacktracking(source.ColumnKeeps, sourceStart, maximumEnd,
                        sourceStart + available, freshHeight, freshColumn)
                    && !(endsPage && ColumnKeepRequiresBacktracking(source.PageKeeps, sourceStart, maximumEnd,
                        sourceStart + available, freshHeight, freshColumn))) {
                    end = child.Height;
                } else if (truncated > 0.0001D && remaining - truncated <= available + 0.0001D) {
                    end = child.Height - truncated;
                } else {
                    // A cut reads the constraints within its column, not those of the whole flow.
                    ChargeLayoutOperations((long)Math.Ceiling(Math.Max(0D, Math.Min(1D, available / Math.Max(1D, source.Metrics.Height)))
                        * (source.Metrics.LineBreakGroups.Count + source.Metrics.AvoidBreakRanges.Count)), "column source constraints");
                    end = FindFragmentEnd(source.Metrics, sourceStart, available,
                        Math.Min(maximumEnd, nextForced), fullPageHeight: freshHeight,
                        fragmentationScope: endsPage ? HtmlFragmentationScope.Column | HtmlFragmentationScope.Page
                            : HtmlFragmentationScope.Column, isFreshFragmentainer: freshColumn,
                        edgesBelow: edgesBelow) - childSourceStart;
                    if (end <= start + 0.0001D
                        && (y - edgesAbove > 0.0001D || columnHeight < freshHeight - 0.0001D)) {
                        if (column + 2 > maximumGeneratedColumns) {
                            if (throwOnLimit) EnsureMultiColumnLimit(column + 2, pageBands);
                            return new MultiColumnPlan(fragments, column + 2, usedHeight);
                        }
                        column++;
                        y = floats?.Top(column) ?? 0D;
                        continue;
                    }
                    if (end <= start + 0.0001D && header != null) {
                        // Not even one row fits below the header.
                        y -= edgesAbove;
                        withoutHeader = true;
                        continue;
                    }
                    if (end <= start + 0.0001D && boxes is { Clones: true }) {
                        // Not even one line fits between the edges.
                        y -= edgesAbove;
                        withoutEdges = true;
                        continue;
                    }
                    if (end <= start + 0.0001D) end = FindNextColumnBreak(child, start);
                    if (childSourceStart + end >= nextForced - 0.0001D) {
                        end = nextForced - childSourceStart;
                        forcedEnd = true;
                    }
                }

                HtmlRenderTrailingGroup? footer = null;
                if (repeatedTables != null && end < child.Height - 0.0001D) {
                    end = ReserveColumnTableFooter(repeatedTables, source, childSourceStart, start, end, available,
                        Math.Min(maximumEnd, nextForced) - childSourceStart, ColumnHeightAt, freshHeight, freshColumn,
                        endsPage ? HtmlFragmentationScope.Column | HtmlFragmentationScope.Page : HtmlFragmentationScope.Column, edgesBelow, out footer);
                    forcedEnd = Math.Abs(childSourceStart + end - nextForced) <= 0.0001D;
                    if (end <= start + 0.0001D) {
                        if (column + 2 > maximumGeneratedColumns) {
                            if (throwOnLimit) EnsureMultiColumnLimit(column + 2, pageBands);
                            return new MultiColumnPlan(fragments, column + 2, usedHeight);
                        }
                        column++;
                        y = floats?.Top(column) ?? 0D;
                        continue;
                    }
                }

                if (notes != null || floats != null) {
                    CheckCancellation();
                    ChargeLayoutOperation("column note body fragmentation");
                    // A forced atomic fragment may exceed a fresh column, but
                    // must never paint through an existing note reservation.
                    if ((notes?.Reserved(column) ?? 0D) + (floats?.Reserved(column) ?? 0D) > 0.0001D
                        && end - start > available + 0.0001D) {
                        EnsureMultiColumnLimit(column + 2, pageBands);
                        column++;
                        y = floats?.Top(column) ?? 0D;
                        continue;
                    }
                    if (notes != null) {
                        end = RestrictFragmentBeforeDeferredColumnCall(child, start, end, column, freshHeight, notes);
                        forcedEnd = Math.Abs(childSourceStart + end - nextForced) <= 0.0001D;
                    }
                    if (end <= start + 0.0001D) {
                        EnsureMultiColumnLimit(column + 2, pageBands);
                        column++;
                        y = floats?.Top(column) ?? 0D;
                        continue;
                    }
                }

                if (footer != null && end <= footer.StartsAt + 0.0001D) footer = null;
                double height = Math.Max(0.01D, end - start);
                fragments.Add(new MultiColumnFragment(child, start, end, column, y,
                    backgroundWindowEnd: start + available, repeatsEdges: boxes != null) {
                    Repeats = header == null && footer == null ? null : new ColumnTableRepeats(repeatedTables!, header, footer)
                });
                withoutEdges = withoutHeader = false;
                double edges = (boxes?.Below(end) ?? 0D) + (footer?.Height ?? 0D);
                balanceExtent = Math.Max(balanceExtent, y + (start <= 0.0001D
                    && end >= child.Height - 0.0001D ? childContentExtent : height + edges));
                y += height + edges;
                usedHeight = Math.Max(usedHeight, y);
                // The repeated footer below the last rows stands for the one of the table.
                start = footer != null && end >= footer.ContentEndsAt - 0.0001D ? Math.Min(footer.SourceEndsAt, end + footer.Height) : end;
                if (start < child.Height - 0.0001D && !forcedEnd) {
                    // A natural cut discards only a proven unpainted margin.
                    // Consume it before advancing so a following forced sibling
                    // boundary does not create a second empty column.
                    double beforeMargin = start;
                    start = SkipUnpaintedLeadingMarginAtPageStart(child, start, HtmlFragmentationScope.Column);
                    if (start > beforeMargin + 0.0001D && start >= child.Height - 0.0001D)
                        pendingNaturalAdvance = true;
                }
                if (start < child.Height - 0.0001D && !forcedEnd) {
                    if (column + 2 > maximumGeneratedColumns) {
                        if (throwOnLimit) EnsureMultiColumnLimit(column + 2, pageBands);
                        return new MultiColumnPlan(fragments, column + 2, usedHeight);
                    }
                    column++;
                    y = floats?.Top(column) ?? 0D;
                }
            }
            childSourceStart += child.Height;
        }
        return new MultiColumnPlan(fragments, fragments.Count == 0 ? 1 : column + 1, usedHeight,
            balanceExtent: Math.Max(usedHeight, balanceExtent));

        // The height of the column that holds a position of the current block.
        double ColumnHeightAt(double offset) {
            for (int index = fragments.Count - 1; index >= 0 && ReferenceEquals(fragments[index].Block, current); index--)
                if (fragments[index].Start <= offset + 0.0001D && offset < fragments[index].End) return Height(fragments[index].Column);
            return Height(column);

            double Height(int at) => pageBands?.Height(at) ?? targetHeight;
        }

        double NextForcedColumnBoundary() {
            while (forcedIndex < source.Forced.Count
                && !source.Forced[forcedIndex].Column
                && (pageBands == null || source.Forced[forcedIndex].Page == HtmlPageBreakTarget.None)) forcedIndex++;
            return forcedIndex < source.Forced.Count ? source.Forced[forcedIndex].Offset : double.PositiveInfinity;
        }

        bool ApplyForcedColumnBoundaries(double offset, int childIndex) {
            int originalColumn = column;
            while (NextForcedColumnBoundary() <= offset + 0.0001D
                && source.Forced[forcedIndex].ChildIndex <= childIndex) {
                CheckCancellation();
                ChargeLayoutOperation("authored column advance");
                HtmlPageBreakTarget page = source.Forced[forcedIndex].Page;
                column = pageBands != null && page != HtmlPageBreakTarget.None ? pageBands.NextPageColumn(column, page) : column + 1;
                forcedColumn = column;
                if (throwOnLimit) EnsureMultiColumnLimit(column + 1, pageBands);
                y = floats?.Top(column) ?? 0D;
                forcedIndex++;
            }
            return column != originalColumn;
        }
    }

    /// <summary>The margin above a box that moves to the next column on its own ends with the column before it.</summary>
    private double SkipMarginAboveColumn(HtmlRenderFlowBlock child) {
        double margin = child.HasCollapsibleMargins ? Math.Max(0D, child.CollapsibleMarginTop - child.LeadingFlowAdjustment) : 0D;
        return margin <= 0.0001D || margin >= child.Height - 0.0001D
            || child.RunningStringAssignments.Any(item => item.Offset < margin - 0.0001D)
            || SliceBlockVisuals(child, 0D, margin).Any(visual => ContainsPageStartMarginContent(visual, child)) ? 0D : margin;
    }

    private IReadOnlyList<HtmlRenderVisual> SliceColumnFragmentVisuals(MultiColumnFragment fragment) =>
        fragment.Start <= 0.0001D && fragment.End >= fragment.Block.Height - 0.0001D
            ? fragment.Block.Visuals
            : SliceDividedColumnVisuals(fragment);

    private bool _slicesColumn;

    private IReadOnlyList<HtmlRenderVisual> SliceDividedColumnVisuals(MultiColumnFragment fragment) {
        PagedBackgroundWindow? window = fragment.BackgroundWindowEnd is { } backgroundEnd
            ? new PagedBackgroundWindow(backgroundEnd, fragment.Repeats?.Footer is { } footer && fragment.End >= footer.ContentEndsAt - 0.0001D
                ? footer.SourceEndsAt : null, fragment.End + fragment.Below) : null;
        BoxDivision? outer = _boxDivision;
        bool outerSlicesColumn = _slicesColumn;
        _slicesColumn = true;
        if (ResolveDividedBoxes(fragment.Block) is { } boxes) _boxDivision = new BoxDivision(boxes, fragment.Start, fragment.End,
            fragment.BackgroundWindowEnd ?? fragment.End, fragment.RepeatsEdges, fragment.RepeatsEdges) { RetainsParts = true };
        try {
            return fragment.Repeats != null ? SliceRepeatedColumnTable(fragment, window)
                : SliceBlockVisuals(fragment.Block, fragment.Start, fragment.End, window);
        } finally {
            _boxDivision = outer;
            _slicesColumn = outerSlicesColumn;
        }
    }

    /// <summary>Measures unshifted in-flow content without turning decoration or positioned paint into column size.</summary>
    private double ResolveColumnInFlowExtent(HtmlRenderFlowBlock block) {
        if (block.OwnerElement == null || !_layoutStyles.TryGetValue(block.OwnerElement, out HtmlRenderBoxStyle? style)
            || !style.ExplicitHeight.HasValue && !style.MaxHeight.HasValue && !style.AspectRatio.HasValue)
            return block.Height;
        double extent = block.Height;
        foreach (HtmlRenderVisual visual in block.Visuals) extent = Math.Max(extent, End(visual));
        return extent;

        double End(HtmlRenderVisual visual) {
            CheckCancellation();
            ChargeLayoutOperation("column in-flow overflow sizing");
            if (visual.IsOutOfFlowPaint || visual.PaintPhase == HtmlRenderPaintPhase.Float
                || visual.AtomicSourcePaintPhase == HtmlRenderPaintPhase.Float) return 0D;
            if (visual.PaintChildren is { } children) {
                double end = 0D;
                foreach (HtmlRenderVisual child in children) end = Math.Max(end, End(child));
                if (visual is HtmlRenderClipGroup { ClipVertical: true })
                    end = Math.Min(end, visual.LayoutY + visual.LayoutHeight);
                return end;
            }
            return visual is HtmlRenderText or HtmlRenderImage or HtmlRenderFormField
                ? visual.LayoutY + visual.LayoutHeight : 0D;
        }
    }

    private static double FindNextColumnBreak(HtmlRenderFlowBlock block, double start) {
        double next = block.BreakOffsets.FirstOrDefault(offset => offset > start + 0.0001D);
        if (next <= start + 0.0001D) next = block.Height;
        foreach (HtmlRenderBreakRange range in block.SafeBreakRanges) {
            if (range.End <= start + 0.0001D) continue;
            double candidate = range.Start > start + 0.0001D ? range.Start : range.End;
            next = Math.Min(next, candidate);
            break;
        }
        return next;
    }

    private IReadOnlyList<double> ResolveMultiColumnBreakOffsets(MultiColumnPlan plan, double contentY, double outerHeight) {
        if (plan.PaintFragments.Count == 0) return new[] { outerHeight };
        var offsetsByColumn = new List<HashSet<long>>(plan.PaintColumnCount);
        var heightsByColumn = new double[plan.PaintColumnCount];
        for (int column = 0; column < plan.PaintColumnCount; column++) offsetsByColumn.Add(new HashSet<long> { 0L });
        var candidates = new SortedSet<long>();
        foreach (MultiColumnFragment fragment in plan.PaintFragments) {
            if (!fragment.CarriesSourceFlow) continue;
            HashSet<long> offsets = offsetsByColumn[fragment.Column];
            AddColumnBreak(offsets, candidates, fragment.Top);
            AddColumnBreak(offsets, candidates, fragment.Bottom);
            heightsByColumn[fragment.Column] = Math.Max(heightsByColumn[fragment.Column], fragment.Bottom);
            foreach (double childOffset in fragment.Block.BreakOffsets) {
                if (!fragment.CanBreakAt(childOffset)) continue;
                AddColumnBreak(offsets, candidates, fragment.Y + childOffset - fragment.Start);
            }
        }

        var resolved = new List<double>();
        foreach (long candidateKey in candidates) {
            double candidate = candidateKey / 10000D;
            if (candidate <= 0.0001D) continue;
            bool safe = true;
            for (int column = 0; column < plan.PaintColumnCount; column++) {
                if (candidate >= heightsByColumn[column] - 0.0001D) continue;
                if (offsetsByColumn[column].Contains(candidateKey)) continue;
                safe = false;
                break;
            }
            if (safe && IsLegalColumnPaintCut(plan, candidate)) resolved.Add(Math.Min(outerHeight, contentY + candidate));
        }
        resolved.Add(outerHeight);
        return resolved;
    }

    private static void AddColumnBreak(ISet<long> offsets, ISet<long> candidates, double value) {
        long key = (long)Math.Round(value * 10000D, MidpointRounding.AwayFromZero);
        offsets.Add(key);
        candidates.Add(key);
    }

    private static IEnumerable<HtmlCssRunningStringAssignment> EnumerateMultiColumnRunningStringAssignments(
        MultiColumnPlan plan,
        double offsetY) {
        double totalFlowHeight = plan.PaintFragments.Where(fragment => fragment.CarriesSourceFlow && fragment.Box == null).Sum(fragment => fragment.Height);
        double flowOffset = 0D;
        foreach (MultiColumnFragment fragment in plan.PaintFragments) {
            // The block around a positioned box has its running strings.
            if (!fragment.CarriesSourceFlow || fragment.Box != null) continue;
            bool finalFragment = fragment.End >= fragment.Block.Height - 0.0001D;
            foreach (HtmlCssRunningStringAssignment assignment in fragment.Block.RunningStringAssignments) {
                if (assignment.Offset < fragment.Start - 0.0001D
                    || assignment.Offset > fragment.End + 0.0001D
                    || (!finalFragment && assignment.Offset >= fragment.End - 0.0001D)) {
                    continue;
                }
                double visualOffset = assignment.Offset + offsetY + fragment.Y - fragment.Start;
                double orderOffset = offsetY + (flowOffset + assignment.OrderOffset - fragment.Start)
                    * plan.UsedHeight / Math.Max(0.01D, totalFlowHeight);
                yield return assignment.Place(visualOffset, orderOffset);
            }
            flowOffset += fragment.Height;
        }
    }

    private void EnsureMultiColumnLimit(int count, ColumnPageBands? pageBands = null) {
        // The columns of each page count on their own.
        if (pageBands != null) count = pageBands.ColumnInBand(count - 1) + 1;
        if (count <= _options.MaxColumns) return;
        throw HtmlDomLimit.Exceeded(
            HtmlRenderDiagnosticCodes.MultiColumnLimitExceeded,
            "Multi-column layout exceeded the configured maximum column count.",
            nameof(HtmlRenderOptions.MaxColumns),
            count,
            _options.MaxColumns);
    }

    private void ReportUnsupportedMultiColumnValues(IElement element, HtmlRenderBoxStyle style) {
        var details = new List<string>(4);
        if (style.UnsupportedColumns.Length > 0) details.Add(style.UnsupportedColumns);
        if (style.UnsupportedColumnFill.Length > 0) details.Add("column-fill=" + style.UnsupportedColumnFill);
        if (style.UnsupportedColumnSpan.Length > 0) details.Add("column-span=" + style.UnsupportedColumnSpan);
        if (style.UnsupportedColumnRule.Length > 0) details.Add(style.UnsupportedColumnRule);
        if (_columnContentDepth > 0 && style.UnsupportedColumnBreaks.Length > 0
            && !HasOrdinaryColumnBreakContext(element, style))
            details.Add(style.UnsupportedColumnBreaks.TrimStart(';'));
        if (details.Count == 0) return;
        _diagnostics.Add(
            ComponentName,
            HtmlRenderDiagnosticCodes.MultiColumnValueUnsupported,
            "A multi-column property value used its deterministic fallback.",
            OfficeDiagnosticSeverity.Warning,
            HtmlRenderStyleResolver.DescribeSource(element),
            string.Join(";", details));
    }

    private bool HasOrdinaryColumnBreakContext(IElement element, HtmlRenderBoxStyle style) {
        if (_columnBreakFallbackDepth > 0) return false;
        for (IElement? current = element; current != null; current = current.ParentElement) {
            HtmlRenderBoxStyle currentStyle;
            if (ReferenceEquals(current, element)) currentStyle = style;
            else if (!_layoutStyles.TryGetValue(current, out currentStyle!)) continue;
            if (!ReferenceEquals(current, element) && HasMultiColumnLayout(currentStyle)) return true;
            if (currentStyle.Display is "flex" or "inline-flex" or "grid" or "inline-grid" or "table" or "inline-table"
                || currentStyle.WritingMode != "horizontal-tb" || currentStyle.ColumnSpan == "all"
                || currentStyle.FloatSide != "none" || HasMultiColumnLayout(currentStyle)) return false;
        }
        return false;
    }

    private sealed class MultiColumnPlan {
        internal MultiColumnPlan(IReadOnlyList<MultiColumnFragment> fragments, int columnCount, double usedHeight,
            IReadOnlyList<ColumnRuleBand>? ruleBands = null, double? balanceExtent = null,
            IReadOnlyList<MultiColumnFragment>? paintFragments = null,
            ColumnNotePlan? notes = null, ColumnEdgeFloatPlan? floats = null) {
            Fragments = fragments;
            ColumnCount = columnCount;
            UsedHeight = usedHeight;
            RuleBands = ruleBands;
            BalanceExtent = balanceExtent ?? usedHeight;
            PaintFragments = paintFragments ?? fragments;
            HasPaintOverflow = paintFragments != null;
            Notes = notes;
            Floats = floats;
            PaintColumnCount = Math.Max(columnCount, PaintFragments.Select(fragment => fragment.Column + 1)
                .DefaultIfEmpty(1).Max());
            PaintExtent = paintFragments == null ? usedHeight : Math.Max(usedHeight,
                paintFragments.Select(fragment => fragment.Bottom).DefaultIfEmpty(0D).Max());
        }
        internal IReadOnlyList<MultiColumnFragment> Fragments { get; }
        internal int ColumnCount { get; }
        internal double UsedHeight { get; }
        internal double BalanceExtent { get; }
        internal IReadOnlyList<MultiColumnFragment> PaintFragments { get; }
        internal bool HasPaintOverflow { get; }
        internal int PaintColumnCount { get; }
        internal double PaintExtent { get; }
        internal IReadOnlyList<ColumnRuleBand>? RuleBands { get; }
        internal ColumnNotePlan? Notes { get; }
        internal ColumnEdgeFloatPlan? Floats { get; }

        internal MultiColumnPlan WithReservations(ColumnNotePlan notes, ColumnEdgeFloatPlan floats) =>
            new(Fragments, ColumnCount, UsedHeight, RuleBands, BalanceExtent,
                HasPaintOverflow ? PaintFragments : null, notes, floats);
    }

    private sealed class MultiColumnFragment {
        internal MultiColumnFragment(HtmlRenderFlowBlock block, double start, double end, int column, double y,
            bool carriesSourceFlow = true, double? backgroundWindowEnd = null, bool repeatsEdges = false) {
            Block = block;
            Start = start;
            End = end;
            Column = column;
            Y = y;
            CarriesSourceFlow = carriesSourceFlow;
            BackgroundWindowEnd = backgroundWindowEnd;
            RepeatsEdges = repeatsEdges;
        }
        internal HtmlRenderFlowBlock Block { get; }
        internal double Start { get; }
        internal double End { get; }
        internal int Column { get; }
        internal double Y { get; }
        internal bool CarriesSourceFlow { get; }
        /// <summary>Source-coordinate paint capacity after all canonical column reservations.</summary>
        internal double? BackgroundWindowEnd { get; }
        /// <summary>Whether cloned boxes repeat their edges around this fragment.</summary>
        internal bool RepeatsEdges { get; }
        /// <summary>The distance of a positioned box from the left edge of the column.</summary>
        internal double X { get; private init; }
        /// <summary>The same object for all parts of a positioned box, or null for the content of the columns.</summary>
        internal object? Box { get; private init; }
        internal MultiColumnFragment InBox(object box, double x) => Copy(Column, Y, X + x, box);
        internal MultiColumnFragment MoveTo(int column, double y) => Copy(column, y, X, Box);
        private MultiColumnFragment Copy(int column, double y, double x, object? box) =>
            new(Block, Start, End, column, y, CarriesSourceFlow, BackgroundWindowEnd, RepeatsEdges) { Repeats = Repeats, X = x, Box = box };
        internal double Height => Math.Max(0.01D, End - Start);
        /// <summary>The header and footer that a table repeats in this column, above and below the fragment.</summary>
        internal ColumnTableRepeats? Repeats { get; init; }
        internal double Below => Repeats?.Below ?? 0D;
        internal double Top => Y - (Repeats?.Above ?? 0D);
        internal double Bottom => Y + Height + Below;
        /// <summary>Whether a source position is in the fragment, and not between the rows and their repeated header or footer.</summary>
        internal bool CanBreakAt(double offset) =>
            offset >= Start + (Repeats?.Header == null ? -0.0001D : 0.0001D) && offset <= End - (Repeats?.Footer == null ? -0.0001D : 0.0001D);
    }
}
