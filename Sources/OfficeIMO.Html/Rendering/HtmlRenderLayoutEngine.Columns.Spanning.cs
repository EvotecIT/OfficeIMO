using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private bool TryLayoutSpanningMultiColumnContainer(
        IElement element,
        double containingWidth,
        HtmlRenderBoxStyle style,
        int depth,
        double boxWidth,
        double contentWidth,
        double columnWidth,
        double gap,
        int requestedCount,
        string source,
        IElement? continuationTarget,
        int continuationLogicalCharacters,
        double consumedHeight,
        out HtmlRenderFlowBlock block) {
        block = null!;
        IReadOnlyList<MultiColumnSpanPartition> partitions = ResolveMultiColumnSpanPartitions(element, contentWidth, style, columnWidth, depth);
        if (partitions.Count <= 1) return false;
        using IDisposable sourceFlow = EnterColumnSourceFlow();
        PrepareColumnSourcePositionedRequests(partitions);

        var pieces = new List<HtmlRenderFlowBlock>();
        bool outerPageFlow = _columnContentDepth == 0 && CanUseOuterColumnPageFlow(element, style);
        bool pagedColumnRegion = outerPageFlow && CanPaginateColumnRegion(element, style);
        bool directSpanners = _columnContentDepth == 0
            && (_options.Mode != HtmlRenderMode.Paged || outerPageFlow);
        bool hasPrecedingSpanner = false;
        ColumnPaginationContext? columnContext = null;
        // The page position of the last column set, and the content since then.
        ColumnPaginationContext? origin = null;
        int originPiece = 0;
        double originHeight = 0D;
        double contentHeight = 0D;
        int firstIndex = 0;
        bool resumesInSpanner = false;
        if (continuationTarget != null && _columnContentDepth == 0 && _resumedContent is { ColumnPart: > 0 } resumed
            && ReferenceEquals(resumed.Content, continuationTarget) && resumed.ColumnPart < partitions.Count) {
            firstIndex = resumed.ColumnPart;
        } else if (continuationTarget != null && !ReferenceEquals(element, continuationTarget)) {
            firstIndex = Enumerable.Range(0, partitions.Count)
                .FirstOrDefault(index => ContainsElementOrSelf(partitions[index].Spanner!, continuationTarget) || HoldsColumnSource(partitions[index], partitions[index].Nodes, continuationTarget));
        }
        if (continuationTarget != null) resumesInSpanner = partitions[firstIndex].Spanner is { } started && ContainsElementOrSelf(started, continuationTarget);
        for (int index = firstIndex; index < partitions.Count; index++) {
            CheckCancellation();
            ChargeLayoutOperation("spanning column partition");
            MultiColumnSpanPartition partition = partitions[index];
            bool resumes = continuationTarget != null && index == firstIndex;
            IReadOnlyList<HtmlRenderFlowBlock> children;
            if (resumes && resumesInSpanner) children = Array.Empty<HtmlRenderFlowBlock>();
            else using (EnterColumnSourcePartition(partition, requestedCount)) {
                children = BuildMultiColumnChildBlocks(
                    element, partition.Nodes, columnWidth, style, depth,
                    includeGeneratedBefore: index == 0,
                    includeGeneratedAfter: index == partitions.Count - 1,
                    continuationTarget: resumes ? continuationTarget : null,
                    continuationLogicalCharacters: resumes ? continuationLogicalCharacters : 0);
            }
            RegisterColumnPageBreaks(element, ResolveColumnFlowBreaks(children), pagedColumnRegion);
            HtmlRenderFlowBlock? prefix = pagedColumnRegion && hasPrecedingSpanner && children.Count > 0
                ? BuildSpanningFlowBlock(pieces.Skip(originPiece).Concat(new[] { children[0] }).ToArray(), contentWidth, source, true)
                : null;
            HtmlRenderFlowBlock? columnSet = BuildMultiColumnPartition(
                element,
                children,
                requestedCount,
                columnWidth,
                gap,
                style,
                source,
                contentHeight,
                contentWidth,
                partition.Spanner == null,
                pagedColumnRegion,
                directSpanners && _options.Mode == HtmlRenderMode.Paged
                    && partition.SpannerStyle != null,
                prefix,
                origin,
                originHeight,
                resumes,
                index,
                out ColumnPaginationContext? partitionContext,
                out ColumnPaginationContext? partitionOrigin);
            columnContext ??= partitionContext;
            if (partitionOrigin != null) {
                origin = partitionOrigin;
                originPiece = pieces.Count;
                originHeight = contentHeight;
            }
            if (columnSet != null) {
                pieces.Add(columnSet);
                contentHeight += columnSet.Height;
            }

            if (partition.Spanner == null || partition.SpannerStyle == null) continue;
            RegisterColumnSpannerContainingOwner(partition.Spanner, element);
            RecordNormalFlowPlacement(partition.Spanner, element, 0D, contentHeight, partition.SpannerStyle);
            HtmlRenderFlowBlock spanner = LayoutColumnSpanner(partition.Spanner, contentWidth,
                partition.SpannerStyle, style, partition.SpannerDepth,
                resumes && resumesInSpanner ? continuationTarget : null, continuationLogicalCharacters);
            spanner = ApplyColumnSpannerAncestorSemantics(spanner, partition.SpannerAncestors);
            hasPrecedingSpanner = true;
            if (!directSpanners && (spanner.ForcedBreaks.Any(item => IsForcedPageBreak(item.Target))
                || IsForcedPageBreak(spanner.BreakBefore) || IsForcedPageBreak(spanner.BreakAfter)
                    || partition.SpannerStyle.AvoidBreakBeforeScope != HtmlFragmentationScope.None
                    || partition.SpannerStyle.AvoidBreakAfterScope != HtmlFragmentationScope.None)) {
                _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.MultiColumnValueUnsupported,
                    "Authored fragmentation controls on a column spanner retain the source-flow fallback.",
                    OfficeDiagnosticSeverity.Warning, HtmlRenderStyleResolver.DescribeSource(partition.Spanner),
                    "fragmentation controls on column spanner");
            }
            pieces.Add(spanner);
            contentHeight += spanner.Height;
        }

        HtmlRenderFlowBlock content = ApplyColumnSourceOpacity(
            ApplyDividedClipPaths(BuildSpanningFlowBlock(pieces, contentWidth, source, directSpanners), partitions), partitions);
        if (pagedColumnRegion) RecordColumnPageStarts(element, style, content.InlineBreakProgress, consumedHeight);
        IReadOnlyList<HtmlRenderVisual> contentVisuals = content.Visuals;
        IReadOnlyList<double> contentBreakOffsets = content.BreakOffsets;
        var contentSafeBreakRanges = new List<HtmlRenderBreakRange>(content.SafeBreakRanges);
        IReadOnlyList<HtmlRenderLineBreakGroup> contentLineBreakGroups = content.LineBreakGroups;
        IReadOnlyList<HtmlRenderAvoidBreakRange> contentAvoidBreakRanges = content.AvoidBreakRanges;
        IReadOnlyList<HtmlRenderForcedBreak> contentForcedBreaks = content.ForcedBreaks;
        IReadOnlyList<HtmlCssRunningStringAssignment> runningStringAssignments = content.RunningStringAssignments;

        double boxHeight = ResolveBoxHeight(contentHeight, boxWidth, style);
        double outerHeight = Math.Max(0.01D, style.MarginTop + boxHeight + style.MarginBottom);
        var visuals = new List<HtmlRenderVisual>();
        var positionedRunningStringAssignments = new List<HtmlCssRunningStringAssignment>();
        AddDividedBoxPaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element);
        AppendColumnsPositionedVisuals(element, style, boxWidth, boxHeight, PositionedPaintBand.Negative, visuals, positionedRunningStringAssignments);
        double contentX = style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft;
        double contentY = style.MarginTop + style.BorderTopWidth + style.PaddingTop;
        double pagedPaintExtent = _options.Mode == HtmlRenderMode.Paged && style.OverflowY == "visible"
            ? Math.Max(outerHeight, contentY + content.PagedPaintExtent) : outerHeight;
        double safeContentHeight = columnContext != null
            ? Math.Max(contentHeight, boxHeight - style.VerticalInsets) : contentHeight;
        if (safeContentHeight > contentHeight)
            contentSafeBreakRanges.Add(new HtmlRenderBreakRange(contentHeight, safeContentHeight));
        foreach (HtmlRenderVisual visual in contentVisuals) {
            visuals.Add(visual.Translate(contentX, contentY, visuals.Count));
        }
        AppendColumnsPositionedVisuals(element, style, boxWidth, boxHeight, PositionedPaintBand.NonNegative, visuals, positionedRunningStringAssignments);
        AddDividedBoxOutlinePaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element);

        IEnumerable<double> breakOffsets = contentBreakOffsets
            .Where(offset => offset > 0.0001D && offset < content.PagedPaintExtent - 0.0001D)
            .Select(offset => contentY + offset)
            .Concat(new[] { outerHeight });
        block = new HtmlRenderFlowBlock(
            containingWidth,
            outerHeight,
            visuals,
            style.BreakBefore,
            style.BreakAfter,
            style.AvoidBreakInside,
            source,
            breakOffsets,
            inlineBreakProgress: content.InlineBreakProgress.Select(item => item.Translate(contentY)),
            supportsInlineContinuationReflow: content.SupportsInlineContinuationReflow,
            lineBreakGroups: contentLineBreakGroups.Select(group => group.Translate(contentY)),
            pageName: style.PageName,
            pagedPaintExtent: pagedPaintExtent,
            forcedBreaks: contentForcedBreaks.Select(item => item.Translate(contentY)),
            avoidBreakRanges: contentAvoidBreakRanges.Select(range => range.Translate(contentY)),
            runningStringAssignments: runningStringAssignments
                .Select(assignment => assignment.Translate(contentY))
                .Concat(positionedRunningStringAssignments)
                .OrderBy(assignment => assignment.OrderOffset),
            safeBreakRanges: ConstrainParallelPaintBreakRanges(
                ProjectColumnTerminalSafeBreakRanges(
                    contentSafeBreakRanges, safeContentHeight, contentY, pagedPaintExtent).ToArray(), visuals));
        block.UnfragmentedHeight = columnContext?.UnfragmentedHeight;
        if (columnContext != null && _columnPaginationAttempt is { } attempt
            && ReferenceEquals(attempt.Element, element)) attempt.Context = columnContext;
        if (pagedColumnRegion) RegisterPagedColumnRegion(element, block, containingWidth, style, depth);
        return true;
    }

    /// <summary>Whether the content before a spanner holds an element, also as a part of a box that the spanner divides.</summary>
    private static bool HoldsColumnSource(MultiColumnSpanPartition partition, IEnumerable<INode> nodes, IElement target) {
        foreach (INode node in nodes) {
            if (node is not IElement element || !ContainsElementOrSelf(element, target)) continue;
            if (!partition.Selection.TryGetValue(element, out ColumnSourceFragment? fragment)) return true;
            if (ReferenceEquals(element, target) ? fragment.FirstFragment : HoldsColumnSource(partition, fragment.Nodes, target)) return true;
        }
        return false;
    }

    /// <summary>Retains loss reporting for column controls inside full-width spanners.</summary>
    private HtmlRenderFlowBlock LayoutColumnSpanner(IElement element, double width,
        HtmlRenderBoxStyle style, HtmlRenderBoxStyle parentStyle, int depth,
        IElement? continuationTarget = null, int continuationLogicalCharacters = 0) {
        // The spanner is outside its own column flow. A column-only control
        // would target an outer multicol context, which is absent here.
        if (_columnContentDepth == 0) {
            style = style.Clone();
            if (style.BreakBefore == HtmlPageBreakTarget.Column) style.BreakBefore = HtmlPageBreakTarget.None;
            if (style.BreakAfter == HtmlPageBreakTarget.Column) style.BreakAfter = HtmlPageBreakTarget.None;
            style.AvoidBreakBeforeScope &= ~HtmlFragmentationScope.Column;
            style.AvoidBreakAfterScope &= ~HtmlFragmentationScope.Column;
            style.AvoidBreakInsideScope &= ~HtmlFragmentationScope.Column;
            style.UnsupportedColumnBreaks = string.Empty;
        }
        _columnContentDepth++;
        _columnBreakFallbackDepth++;
        int outerSpannerDepth = _columnSpannerDepth;
        _columnSpannerDepth = _columnContentDepth;
        try {
            return LayoutElement(element, width, style, parentStyle, depth, continuationTarget, continuationTarget == null ? 0 : continuationLogicalCharacters);
        } finally {
            _columnSpannerDepth = outerSpannerDepth;
            _columnBreakFallbackDepth--;
            _columnContentDepth--;
        }
    }

    private HtmlRenderFlowBlock? BuildMultiColumnPartition(
        IElement owner,
        IReadOnlyList<HtmlRenderFlowBlock> children,
        int requestedCount,
        double columnWidth,
        double gap,
        HtmlRenderBoxStyle style,
        string source,
        double offsetY,
        double contentWidth,
        bool finalPartition,
        bool pagedColumnRegion,
        bool extendRuleToPageFragmentEnd,
        HtmlRenderFlowBlock? prefix,
        ColumnPaginationContext? precedingOrigin,
        double precedingOriginHeight,
        bool resumes,
        int part,
        out ColumnPaginationContext? columnContext,
        out ColumnPaginationContext? origin) {
        columnContext = origin = null;
        if (children.Count == 0) return null;
        // Empty ancestor fragments still carry source navigation and boundary
        // facts. They do not allocate a minimum-height column set between two
        // adjacent spanners, which could otherwise displace a fitting line.
        if (children.All(child => child.Height == 0D))
            return BuildSpanningFlowBlock(children, contentWidth, source, false);

        var visuals = new List<HtmlRenderVisual>();
        var breakOffsets = new SortedSet<double>();
        var safeBreakRanges = new List<HtmlRenderBreakRange>();
        var lineBreakGroups = new List<HtmlRenderLineBreakGroup>();
        var avoidBreakRanges = new List<HtmlRenderAvoidBreakRange>();
        var forcedBreaks = new List<HtmlRenderForcedBreak>();
        var runningStringAssignments = new List<HtmlCssRunningStringAssignment>();

        double targetHeight = ResolveSpanningColumnHeight(children, requestedCount, style, offsetY, finalPartition);
        ColumnPageBands? pageBands = pagedColumnRegion
            ? ResolveSpanningColumnPageBands(owner, contentWidth, style, requestedCount, offsetY, prefix,
                precedingOrigin, precedingOriginHeight, out columnContext)
            : null;
        origin = pageBands?.Context;
        bool balanced = !finalPartition || style.ColumnFill != "auto";
        // Balanced columns that end on this page keep their layout.
        if (balanced && pageBands != null && !ResolveColumnFlowBreaks(children).HasPageBreaks && targetHeight <= pageBands.FirstHeight + 0.0001D) {
            pageBands = null;
            columnContext = null;
        }
        bool hadPhysicalColumnBands = pageBands != null;
        MultiColumnPlan BuildPlan() => BuildMultiColumnPlan(children, targetHeight, _options.MaxColumns,
            throwOnLimit: true, pageBands: pageBands, balanceVisibleOverflow: balanced,
            resumesAfterCut: resumes && ResolveColumnFlowBreaks(children).PageBreakBefore == HtmlPageBreakTarget.None);
        MultiColumnPlan plan = BuildPlan();
        if (pageBands != null && balanced) plan = BalanceLastColumnBand(children, plan, pageBands, requestedCount, BuildPlan);
        if (pageBands != null)
            plan = ProjectMultiColumnPaintOverflow(plan, targetHeight, pageBands);
        if (pageBands == null && (hadPhysicalColumnBands || ResolveDeclaredColumnContentHeight(style).HasValue
            || balanced))
            plan = ProjectMultiColumnPaintOverflow(plan, targetHeight, pageBands);
        EnsureMultiColumnLimit(plan.ColumnCount, pageBands);
        if (_options.Mode == HtmlRenderMode.Paged && pageBands == null && balanced && plan.ColumnCount > requestedCount) {
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.MultiColumnValueUnsupported,
                "Balanced spanning-set overflow across physical pages retains the source-flow fallback.",
                OfficeDiagnosticSeverity.Warning, source, "balanced spanning-set overflow");
        }
        double minimumExtent = pageBands?.MinimumBoxExtent(plan.ColumnCount) ?? 0D;
        IReadOnlyList<double> pageBreaks = Array.Empty<double>();
        HtmlInlineBreakProgress[] pageProgress = ResolveColumnPageProgress(plan, pageBands, children, includesStart: true)
            .Select(item => item.InColumnPart(part)).ToArray();
        double? declaredHeight = ResolveDeclaredColumnContentHeight(style);
        bool shortDefiniteColumns = declaredHeight.HasValue && pageBands == null
            && declaredHeight.Value < _activePageGeometry.ContentHeight - 0.0001D;
        if (pageBands != null || finalPartition && style.OverflowX == "visible" && style.OverflowY == "visible" && !shortDefiniteColumns)
            plan = ResolvePagedColumnOverflow(plan, requestedCount, targetHeight, out pageBreaks, pageBands);
        foreach (double offset in pageBreaks) forcedBreaks.Add(new HtmlRenderForcedBreak(offset, HtmlPageBreakTarget.Page));
        double partitionHeight = Math.Max(minimumExtent, Math.Max(targetHeight, plan.UsedHeight));
        if (pageBands != null) {
            // A single sequential column can shrink to its painted extent. An
            // advance to another column consumes the complete physical band.
            partitionHeight = Math.Max(minimumExtent, plan.UsedHeight);
        }
        AddColumnRuleVisuals(visuals, style, 0D, 0D, columnWidth, gap,
            plan.PaintColumnCount, partitionHeight, source, plan.RuleBands,
            extendToPageFragmentEnd: extendRuleToPageFragmentEnd);
        foreach (MultiColumnFragment fragment in plan.PaintFragments) {
            double x = fragment.Column * (columnWidth + gap) + fragment.X;
            double y = fragment.Y;
            IReadOnlyList<HtmlRenderVisual> fragmentVisuals = SliceColumnFragmentVisuals(fragment);
            foreach (HtmlRenderVisual visual in fragmentVisuals) {
                visuals.Add(PlaceColumnVisual(fragment, requestedCount, visual.Translate(x, y, visuals.Count)));
            }
        }

        foreach (double offset in ResolveMultiColumnBreakOffsets(plan, 0D, plan.PaintExtent)) {
            breakOffsets.Add(offset);
        }
        foreach (HtmlRenderBreakRange range in ResolveMultiColumnSafeBreakRanges(plan)) {
            safeBreakRanges.Add(range);
        }
        if (pageBands != null && partitionHeight > plan.UsedHeight)
            safeBreakRanges.Add(new HtmlRenderBreakRange(plan.UsedHeight, partitionHeight));
        foreach (HtmlRenderLineBreakGroup group in EnumerateMultiColumnLineBreakGroups(plan, 0D)) {
            lineBreakGroups.Add(group);
        }
        foreach (HtmlRenderAvoidBreakRange range in EnumerateMultiColumnAvoidBreakRanges(plan, 0D)) {
            avoidBreakRanges.Add(range);
        }
        foreach (HtmlCssRunningStringAssignment assignment in EnumerateMultiColumnRunningStringAssignments(plan, 0D)) {
            runningStringAssignments.Add(assignment);
        }
        return new HtmlRenderFlowBlock(contentWidth, partitionHeight, visuals,
            resumes ? HtmlPageBreakTarget.None : ResolveColumnFlowBreaks(children).PageBreakBefore, ResolveColumnFlowBreaks(children).PageBreakAfter, false, source, breakOffsets,
            lineBreakGroups: lineBreakGroups, forcedBreaks: forcedBreaks,
            inlineBreakProgress: pageProgress, supportsInlineContinuationReflow: pageProgress.Length > 0,
            avoidBreakRanges: avoidBreakRanges, safeBreakRanges: safeBreakRanges,
            runningStringAssignments: runningStringAssignments,
            pagedPaintExtent: Math.Max(partitionHeight, plan.PaintExtent));
    }

}
