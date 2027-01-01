using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private bool TryLayoutColumnFlexContainer(
        IElement element,
        double containingWidth,
        HtmlRenderBoxStyle style,
        int depth,
        List<FlexItem> items,
        IReadOnlyList<HtmlCssRunningStringAssignment> runningElementAssignments,
        PagedFloatBoundary? pageBoundary,
        out HtmlRenderFlowBlock block) {
        double availableWidth = Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight);
        double boxWidth = ResolveBoxWidth(availableWidth, style);
        double contentWidth = Math.Max(1D, boxWidth - style.HorizontalInsets);
        bool wrapping = style.FlexWrap != "nowrap";
        bool initialPageBoundaries = style.FlexDirection == "column"
            && (!wrapping || !style.ExplicitHeight.HasValue);
        if (style.UnsupportedRowGap.Length > 0) ReportUnsupportedFlexValue(element, "row-gap=" + style.UnsupportedRowGap);
        if (wrapping && style.UnsupportedColumnGap.Length > 0) ReportUnsupportedFlexValue(element, "column-gap=" + style.UnsupportedColumnGap);

        List<FlexItem> orderedItems = items.OrderBy(item => item.Style.Order).ThenBy(item => item.SourceIndex).ToList();
        foreach (FlexItem item in orderedItems) {
            CheckCancellation();
            if (item.Element != null) item.Style = ResolveIntrinsicWidths(item.Element, item.Style, contentWidth, depth + 1);
            item.HasExplicitCrossSize = item.Style.ExplicitWidth.HasValue;
            item.CrossBasis = ResolveColumnFlexCrossBasis(item, contentWidth);
            string alignment = ResolveFlexAlignment(item.Style.AlignSelf, style.AlignItems);
            double initialCrossSize = !wrapping && alignment == "stretch" && !HasColumnFlexCrossAutoMargin(item.Style) ? contentWidth : item.CrossBasis;
            ApplyColumnFlexCrossSize(item, initialCrossSize);
            if (item.Element != null) item.Style = ResolveIntrinsicHeightLimits(item.Element, item.Style, Math.Max(1D, initialCrossSize), style, depth + 1);
            item.InitialCrossSize = initialCrossSize;
        }
        MeasureColumnFlexItems(orderedItems, style, depth, initialPageBoundaries, pageBoundary.HasValue);

        bool hasDefiniteHeight = style.ExplicitHeight.HasValue;
        double heightReference = hasDefiniteHeight
            ? Math.Max(0D, style.BorderBox ? style.ExplicitHeight!.Value - style.VerticalInsets : style.ExplicitHeight!.Value)
            : 0D;
        foreach (FlexItem item in orderedItems) item.Basis = ResolveColumnFlexBasis(item, heightReference, hasDefiniteHeight);

        double mainGap = orderedItems.Count > 1 ? style.RowGap : 0D;
        double naturalContentHeight = orderedItems.Sum(item => ClampFlexMainSize(item, item.Basis, vertical: true))
            + mainGap * Math.Max(0, orderedItems.Count - 1);
        double boxHeight = ResolveBoxHeight(naturalContentHeight, boxWidth, style);
        double contentHeight = Math.Max(0D, boxHeight - style.VerticalInsets);
        string effectiveWrap = wrapping && hasDefiniteHeight ? style.FlexWrap : "nowrap";
        List<FlexLine> lines = CreateFlexLines(orderedItems, effectiveWrap, contentHeight, mainGap, vertical: true);
        bool retainsPageBoundaries = lines.Count == 1 && style.FlexDirection == "column";
        if (initialPageBoundaries != retainsPageBoundaries) {
            // Line grouping uses source-flow sizes. Once that grouping retains
            // page controls, refresh intrinsic sizes before allocating offsets.
            MeasureColumnFlexItems(orderedItems, style, depth, retainsPageBoundaries, pageBoundary.HasValue);
            foreach (FlexItem item in orderedItems) item.Basis = ResolveColumnFlexBasis(item, heightReference, hasDefiniteHeight);
            initialPageBoundaries = retainsPageBoundaries;
        }
        foreach (FlexLine line in lines) {
            CheckCancellation();
            double availableForItems = Math.Max(0D, contentHeight - mainGap * Math.Max(0, line.Items.Count - 1));
            ResolveFlexMainSizes(line.Items, availableForItems, vertical: true);
            line.CrossSize = line.Items.Count == 0 ? 0D : line.Items.Max(item => item.CrossBasis);
        }
        double allocatedContentHeight = orderedItems.Sum(item => item.MainSize)
            + mainGap * Math.Max(0, orderedItems.Count - 1);

        string source = HtmlRenderStyleResolver.DescribeSource(element);
        double crossGap = lines.Count > 1 ? style.ColumnGap : 0D;
        ResolveFlexLineOffsets(lines, style, contentWidth, crossGap, source, IsRightToLeft(style));
        double contentY = style.MarginTop + style.BorderTopWidth + style.PaddingTop;
        bool pagedAutoColumn = pageBoundary.HasValue && !hasDefiniteHeight && lines.Count == 1;
        int layoutPasses = pagedAutoColumn ? Math.Min(8, orderedItems.Count + 2) : 1;
        for (int pass = 0; pass < layoutPasses; pass++) {
            bool grew = false;
            foreach (FlexLine line in lines) {
                CheckCancellation();
                ResolveFlexMainOffsets(line.Items, style, contentHeight, mainGap, style.FlexDirection == "column-reverse", vertical: true, source: source);
                foreach (FlexItem item in line.Items) {
                    string alignment = ResolveFlexAlignment(item.Style.AlignSelf, style.AlignItems);
                    double targetCrossSize = alignment == "stretch" && !item.HasExplicitCrossSize && !HasColumnFlexCrossAutoMargin(item.Style) ? line.CrossSize : item.CrossBasis;
                    bool mainSizeWasDefinite = item.Style.ExplicitHeight.HasValue;
                    bool canReuseInitialLayout = initialPageBoundaries == retainsPageBoundaries
                        && Math.Abs(targetCrossSize - item.InitialCrossSize) <= 0.0001D
                        && Math.Abs(line.CrossSize - item.InitialCrossSize) <= 0.0001D
                        && Math.Abs(item.MainSize - item.Block!.Height) <= 0.0001D
                        && (!hasDefiniteHeight || mainSizeWasDefinite);
                    if (canReuseInitialLayout && !pageBoundary.HasValue && item.SizeOnlyStyle != null) {
                        // The first layout stands after all, so its content is needed too.
                        HtmlRenderBoxStyle allocated = item.Style;
                        item.Style = item.SizeOnlyStyle;
                        item.Block = LayoutFlexItem(item, Math.Max(1D, item.InitialCrossSize), style, depth + 1,
                            retainsPageBoundaries: retainsPageBoundaries);
                        item.Style = allocated;
                    }
                    bool unchangedAutoColumns = !mainSizeWasDefinite && HasMultiColumnLayout(item.Style)
                        && Math.Abs(item.MainSize - (item.Block!.UnfragmentedHeight ?? item.Block.Height)) <= 0.0001D;
                    bool unchangedProjectedWrapper = !mainSizeWasDefinite && !HasMultiColumnLayout(item.Style)
                        && item.Block!.UnfragmentedHeight is double sourceHeight
                        && Math.Abs(item.MainSize - sourceHeight) <= 0.0001D;
                    if (unchangedAutoColumns && hasDefiniteHeight) {
                        ApplyColumnFlexMainSize(item);
                        item.Style.IntrinsicColumnHeightAllocation = true;
                    } else if (unchangedProjectedWrapper) {
                        // Its columns may use less paint height after projection,
                        // but the flex allocation still owns the wrapper edges.
                        ApplyColumnFlexMainSize(item);
                        item.Style.AutoHeightLayoutStretch = true;
                    }
                    ApplyColumnFlexCrossSize(item, targetCrossSize);
                    // Reusing an unchanged intrinsic block does not make its
                    // auto height definite. Preserve that basis for pagination.
                    if (!unchangedAutoColumns && (!canReuseInitialLayout || hasDefiniteHeight || mainSizeWasDefinite)
                        && (!pageBoundary.HasValue || hasDefiniteHeight || item.Style.ExplicitHeight.HasValue)) ApplyColumnFlexMainSize(item);
                    if (!canReuseInitialLayout || pageBoundary.HasValue) {
                        PagedFloatBoundary? itemBoundary = pageBoundary?.Shift(contentY + item.MainOffset);
                        if (itemBoundary.HasValue && item.Element != null
                            && item.MainOffset > 0.0001D
                            && item.Block!.Height > itemBoundary.Value.RemainingHeight + 0.0001D
                            && itemBoundary.Value.RemainingHeight > 0.0001D
                            && FindFragmentEnd(item.Block, 0D, itemBoundary.Value.RemainingHeight,
                                fullPageHeight: itemBoundary.Value.PageHeight) <= 0.0001D
                            && ContainsFloatingDescendant(item.Element, line.CrossSize, item.Style, depth + 1)) {
                            // Pagination will carry the whole item to the next page.
                            // Layout its floats at that page's origin, not at the
                            // abandoned remainder of the preceding page.
                            itemBoundary = new PagedFloatBoundary(itemBoundary.Value.PageHeight, itemBoundary.Value.PageHeight);
                            _pagedFloatDeferredInRelayout = true;
                        }
                        item.Block = LayoutFlexItem(item, Math.Max(1D, line.CrossSize), style, depth + 1,
                            itemBoundary, retainsPageBoundaries);
                    }
                    if (pagedAutoColumn && !mainSizeWasDefinite && item.Style.FlexBasis == "auto"
                        && item.Block!.Height > item.MainSize + 0.0001D) {
                        item.MainSize = item.Block.Height;
                        contentHeight = line.Items.Sum(candidate => candidate.MainSize)
                            + mainGap * Math.Max(0, line.Items.Count - 1);
                        ResolveFlexMainOffsets(line.Items, style, contentHeight, mainGap,
                            style.FlexDirection == "column-reverse", vertical: true, source: source);
                        grew = true;
                    }
                    item.CrossOffset = ResolveColumnFlexCrossOffset(item, style, line.CrossSize);
                }
            }
            if (!grew) break;
        }

        if (pageBoundary.HasValue && !hasDefiniteHeight && lines.Count == 1) {
            double usedContentHeight = lines[0].Items.Count == 0
                ? 0D
                : lines[0].Items.Max(item => item.MainOffset + item.Block!.Height);
            // Projection can shorten the painted column set without shrinking
            // the flex container's original allocation. Retain its blank tail.
            contentHeight = Math.Max(allocatedContentHeight, usedContentHeight);
            boxHeight = ResolveBoxHeight(contentHeight, boxWidth, style);
        }
        double outerHeight = Math.Max(0.01D, style.MarginTop + boxHeight + style.MarginBottom);
        var visuals = new List<HtmlRenderVisual>();
        var positionedRunningStringAssignments = new List<HtmlCssRunningStringAssignment>();
        AddDividedBoxPaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element);
        double contentX = style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft;
        var itemPaintLayers = new List<FlowPaintLayer>();
        foreach (FlexLine line in lines) {
            CheckCancellation();
            foreach (FlexItem item in line.Items) {
                if (item.Element != null) {
                    RecordNormalFlowPlacement(item.Element, element, line.CrossOffset + item.CrossOffset, item.MainOffset, item.Style);
                }
                itemPaintLayers.Add(new FlowPaintLayer(
                    item.Block!,
                    contentX + line.CrossOffset + item.CrossOffset,
                    contentY + item.MainOffset,
                    itemPaintLayers.Count));
            }
        }
        AppendBlockPositionedVisuals(
            element,
            Math.Max(1D, boxWidth - style.BorderLeftWidth - style.BorderRightWidth),
            Math.Max(0.01D, boxHeight - style.BorderTopWidth - style.BorderBottomWidth),
            style.MarginLeft + style.BorderLeftWidth,
            style.MarginTop + style.BorderTopWidth,
            PositionedPaintBand.Negative,
            style,
            itemPaintLayers, 0D, 0D,
            visuals,
            positionedRunningStringAssignments);
        AppendFlowPaintLayers(visuals, itemPaintLayers.Where(layer => !layer.Block.StackingZIndex.HasValue));
        AppendBlockPositionedVisuals(
            element,
            Math.Max(1D, boxWidth - style.BorderLeftWidth - style.BorderRightWidth),
            Math.Max(0.01D, boxHeight - style.BorderTopWidth - style.BorderBottomWidth),
            style.MarginLeft + style.BorderLeftWidth,
            style.MarginTop + style.BorderTopWidth,
            PositionedPaintBand.NonNegative,
            style,
            itemPaintLayers, 0D, 0D,
            visuals,
            positionedRunningStringAssignments);
        AddDividedBoxOutlinePaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element);

        IEnumerable<double>? breakOffsets = lines.Count != 1
            ? null
            : lines[0].Items.SelectMany(item =>
                    new[] { contentY + item.MainOffset }
                        .Concat(item.Block!.BreakOffsets.Select(offset => contentY + item.MainOffset + offset)))
                .Distinct()
                .OrderBy(offset => offset);
        IEnumerable<HtmlRenderLineBreakGroup> lineBreakGroups = lines.SelectMany(line => line.Items.SelectMany(item =>
            item.Block!.LineBreakGroups.Select(group => group.Translate(contentY + item.MainOffset))));
        // Wrapped columns share one page offset but contain independent vertical
        // flows. Only a single column can safely lend repeat groups to it.
        IEnumerable<FlexLine> repeatLines = lines.Count == 1 ? lines : Array.Empty<FlexLine>();
        IEnumerable<HtmlRenderContinuationGroup> continuationGroups = repeatLines.SelectMany(line => line.Items.SelectMany(item =>
            item.Block!.ContinuationGroups.Select(group => group.Translate(
                contentX + line.CrossOffset + item.CrossOffset, contentY + item.MainOffset))));
        IEnumerable<HtmlRenderTrailingGroup> trailingGroups = repeatLines.SelectMany(line => line.Items.SelectMany(item =>
            item.Block!.TrailingGroups.Select(group => group.Translate(
                contentX + line.CrossOffset + item.CrossOffset, contentY + item.MainOffset))));
        IReadOnlyList<HtmlRenderBreakRange> safeBreakRanges = lines.Count == 1 && style.FlexDirection == "column"
            ? CollectSafeParallelBreakRanges(itemPaintLayers.Select(layer => (layer.Block, layer.Y)), outerHeight,
                sourceRanges: EnumerateUnfragmentedAllocationBreakRanges(itemPaintLayers, outerHeight,
                    includeContainerTail: itemPaintLayers.Any(layer => layer.Block.UnfragmentedHeight.HasValue))
                    .Concat(AddedContainerHeight(contentY, contentHeight, naturalContentHeight, lines[0].Items.Select(item =>
                        (item.Block!, contentY + item.MainOffset, item.Block!.Height > item.Basis + 0.0001D)))))
            : Array.Empty<HtmlRenderBreakRange>();
        safeBreakRanges = ConstrainParallelPaintBreakRanges(safeBreakRanges, visuals);
        block = new HtmlRenderFlowBlock(
            containingWidth,
            outerHeight,
            visuals,
            style.BreakBefore,
            style.BreakAfter,
            style.AvoidBreakInside,
            source,
            breakOffsets,
            lineBreakGroups: lineBreakGroups,
            continuationGroups: continuationGroups,
            trailingGroups: trailingGroups,
            avoidBreakRanges: ResolveColumnFlexAvoidBreakRanges(lines, style, contentY),
            inlineBreakProgress: ResolveColumnFlexBreakProgress(lines, style, contentY)
                .Concat(ResolveColumnFlexGapProgress(lines, contentY, style.RowGap)).Concat(
                lines.Count != 1 ? Array.Empty<HtmlInlineBreakProgress>()
                    : lines[0].Items.SelectMany(item => item.Block!.InlineBreakProgress
                        .Where(progress => progress.IsFlexGap)
                        .Select(progress => new HtmlInlineBreakProgress(contentY + item.MainOffset + progress.Offset,
                            progress.LogicalCharacters, progress.OwnerElement, progress.IsBlockEntry,
                            progress.PageStartDiscardableMargin, progress.IsBlockExit, progress.IsFlexGap)))),
            pageName: style.PageName ?? (lines.Count == 1 && style.FlexDirection == "column"
                ? lines[0].Items.FirstOrDefault()?.Block?.PageName : null),
            forcedBreaks: ResolveColumnFlexForcedBreaks(lines, style, contentY),
            runningStringAssignments: NormalizeRunningElementAssignmentOrder(
                PlaceDirectRunningElementAssignments(
                        runningElementAssignments,
                        lines.SelectMany(line => line.Items.Select(item =>
                            new RunningElementFlowAnchor(item.SourceIndex, contentY + item.MainOffset))),
                        contentY,
                        contentY + contentHeight)
                    .Concat(itemPaintLayers.SelectMany(layer =>
                        layer.Block.RunningStringAssignments.Select(assignment => assignment.Translate(layer.Y))))
                    .Concat(positionedRunningStringAssignments),
                outerHeight),
            safeBreakRanges: safeBreakRanges) {
            // Each item of a column stands on its own line, so only the first one counts.
            FirstItemBaseline = ResolveFirstItemBaseline(lines.OrderBy(line => line.CrossOffset).Take(1).SelectMany(line => line.Items.OrderBy(item => item.MainOffset).Take(1).Select(item =>
                (item, item.Block!, contentY + item.MainOffset))), style)
        };
        return true;
    }

    /// <summary>Measures item content with the page-boundary contract of its resolved column group.</summary>
    private void MeasureColumnFlexItems(IReadOnlyList<FlexItem> items, HtmlRenderBoxStyle style,
        int depth, bool retainsPageBoundaries, bool needsContent) {
        foreach (FlexItem item in items) {
            CheckCancellation();
            double? contentMinimum = null;
            if (!item.Style.MinHeight.HasValue && item.Style.OverflowY is "visible" or "clip"
                && item.Style.ExplicitHeight.HasValue) {
                // The specified height caps the content minimum; it is not
                // itself that minimum (an empty fixed-height item may shrink).
                HtmlRenderBoxStyle specified = item.Style;
                try {
                    item.Style = specified.Clone();
                    item.Style.ExplicitHeight = null;
                    HtmlRenderFlowBlock measured = MeasureFlexItem(item, Math.Max(1D, item.InitialCrossSize), style, depth + 1,
                        retainsPageBoundaries, out _);
                    contentMinimum = measured.UnfragmentedHeight ?? measured.Height;
                } finally {
                    item.Style = specified;
                }
            }
            bool sizeOnly = false;
            item.Block = needsContent
                ? LayoutFlexItem(item, Math.Max(1D, item.InitialCrossSize), style, depth + 1, retainsPageBoundaries: retainsPageBoundaries)
                : MeasureFlexItem(item, Math.Max(1D, item.InitialCrossSize), style, depth + 1, retainsPageBoundaries, out sizeOnly);
            item.SizeOnlyStyle = sizeOnly ? item.Style : null;
            double sourceHeight = item.Block.UnfragmentedHeight ?? item.Block.Height;
            item.AutomaticMinimumMainSize = item.Style.OverflowY is "visible" or "clip"
                ? Math.Min(contentMinimum ?? sourceHeight, sourceHeight) : 0D;
        }
    }

    private double ResolveColumnFlexCrossBasis(FlexItem item, double contentWidth, int intrinsicDepth = 1, IReadOnlyList<IntrinsicTextRun>? resolvedRuns = null) =>
        resolvedRuns != null
            ? ResolveColumnFlexCrossBasisCore(item, contentWidth, intrinsicDepth, resolvedRuns)
            : ResolveNestedWidths(NestedMeasurementKind.ColumnCrossBasis, item.Element, contentWidth, item.Style, intrinsicDepth, 0,
                (Engine: this, item, contentWidth, intrinsicDepth),
                static call => (0D, call.Engine.ResolveColumnFlexCrossBasisCore(call.item, call.contentWidth, call.intrinsicDepth, null))).Maximum;

    private double ResolveColumnFlexCrossBasisCore(FlexItem item, double contentWidth, int intrinsicDepth, IReadOnlyList<IntrinsicTextRun>? resolvedRuns) {
        HtmlRenderBoxStyle style = item.Style;
        string tag = item.TagName;
        if (IsReplacedImageElementTag(tag) && item.Element != null) {
            double imageOuter = ResolveReplacedImageBoxWidth(item.Element, style) + style.MarginLeft + style.MarginRight;
            return Math.Max(1D, Math.Min(contentWidth, imageOuter));
        }
        if (style.ExplicitWidth.HasValue && !HasUnresolvedIntrinsicWidths(style)) return ResolveColumnFlexOuterWidth(style, contentWidth);
        if (item.Element != null && HasUnresolvedIntrinsicWidths(style))
            return Math.Max(1D, ResolveGridContentContributions(item, contentWidth, intrinsicDepth, includeDescendantInsets: true).Maximum);
        if (tag == "table") return contentWidth;
        double boxBasis;
        IReadOnlyList<IntrinsicTextRun> runs = resolvedRuns ?? ResolveInFlowIntrinsicTextRuns(item, contentWidth, intrinsicDepth);
        double measured = runs.Count == 0 ? 1D : MeasureMaxContentRuns(runs);
        boxBasis = measured + style.HorizontalInsets;

        if (style.MaxWidth.HasValue) boxBasis = Math.Min(boxBasis, style.MaxWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets));
        if (style.MinWidth.HasValue) boxBasis = Math.Max(boxBasis, style.MinWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets));
        double outer = boxBasis + style.MarginLeft + style.MarginRight;
        return Math.Max(1D, Math.Min(contentWidth, outer));
    }

    private double ResolveColumnFlexBasis(FlexItem item, double heightReference, bool hasDefiniteHeight) {
        string basis = item.Style.FlexBasis;
        double measuredHeight = item.Block!.UnfragmentedHeight ?? item.Block.Height;
        if (basis is "stretch" or "-webkit-fill-available") return hasDefiniteHeight ? heightReference : measuredHeight;
        if (basis == "auto" || !hasDefiniteHeight && basis.IndexOf('%') >= 0
            || IsContentFlexBasis(basis) && !HasAuthoredHeight(item.Style)) return measuredHeight;
        if (TryResolveLength(basis, heightReference, item.Style, out double resolved)) {
            double boxBasis = Math.Max(0D, resolved) + (item.Style.BorderBox ? 0D : ResolveFlexItemInsetStyle(item, item.Style).VerticalInsets);
            return boxBasis + item.Style.MarginTop + item.Style.MarginBottom;
        }

        ReportUnsupportedFlexValue(item, "flex-basis=" + basis);
        return measuredHeight;
    }

    private static void ApplyColumnFlexCrossSize(FlexItem item, double targetOuterWidth) {
        if (item.HasExplicitCrossSize) return;
        HtmlRenderBoxStyle style = item.Style.Clone();
        double targetBoxWidth = Math.Max(0.01D, targetOuterWidth - style.MarginLeft - style.MarginRight);
        style.ExplicitWidth = style.BorderBox
            ? targetBoxWidth
            : Math.Max(0.01D, targetBoxWidth - style.HorizontalInsets);
        item.Style = style;
    }

    private void ApplyColumnFlexMainSize(FlexItem item) {
        HtmlRenderBoxStyle style = item.Style.Clone();
        double targetBoxHeight = Math.Max(0.01D, item.MainSize - style.MarginTop - style.MarginBottom);
        style.ExplicitHeight = style.BorderBox
            ? targetBoxHeight
            : Math.Max(0.01D, targetBoxHeight - ResolveFlexItemInsetStyle(item, style).VerticalInsets);
        style.ExplicitHeightIsAssigned = true;
        item.Style = style;
    }

    private double ResolveColumnFlexCrossOffset(FlexItem item, HtmlRenderBoxStyle containerStyle, double lineCrossSize) {
        string alignment = ResolveFlexAlignment(item.Style.AlignSelf, containerStyle.AlignItems);
        double outerWidth = ResolveColumnFlexOuterWidth(item.Style, lineCrossSize);
        double remaining = lineCrossSize - outerWidth;
        if (item.Style.MarginLeftAuto || item.Style.MarginRightAuto) {
            remaining = Math.Max(0D, remaining);
            if (item.Style.MarginLeftAuto && item.Style.MarginRightAuto) return remaining / 2D;
            return item.Style.MarginLeftAuto ? remaining : 0D;
        }
        bool reverse = containerStyle.FlexWrap == "wrap-reverse";
        bool rightToLeft = IsRightToLeft(containerStyle);
        if (alignment == "flex-end") return reverse != rightToLeft ? 0D : remaining;
        if (alignment == "end") return rightToLeft ? 0D : remaining;
        if (alignment == "center") return remaining / 2D;
        if (alignment == "stretch" || alignment == "flex-start") return reverse != rightToLeft ? remaining : 0D;
        // A column has no baseline across its items, so baseline alignment starts at the edge.
        if (alignment == "start" || alignment == "baseline") return rightToLeft ? remaining : 0D;
        ReportUnsupportedFlexValue(item, "align-self=" + alignment);
        return 0D;
    }

    private double ResolveColumnFlexOuterWidth(HtmlRenderBoxStyle style, double availableCrossSize) {
        double available = Math.Max(1D, availableCrossSize - style.MarginLeft - style.MarginRight);
        return style.MarginLeft + ResolveBoxWidth(available, style) + style.MarginRight;
    }

    private static bool HasColumnFlexCrossAutoMargin(HtmlRenderBoxStyle style) => style.MarginLeftAuto || style.MarginRightAuto;
}
