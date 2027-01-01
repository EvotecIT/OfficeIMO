using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private bool TryLayoutFlexContainer(
        IElement element,
        double containingWidth,
        HtmlRenderBoxStyle style,
        int depth,
        IElement? continuationTarget,
        PagedFloatBoundary? pageBoundary,
        out HtmlRenderFlowBlock block) {
        block = null!;
        if (style.FlexWrap != "nowrap" && style.FlexWrap != "wrap" && style.FlexWrap != "wrap-reverse") {
            return false;
        }

        bool row = style.FlexDirection == "row" || style.FlexDirection == "row-reverse";
        bool column = style.FlexDirection == "column" || style.FlexDirection == "column-reverse";
        if (!row && !column) return false;
        double availableWidth = Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight);
        double boxWidth = ResolveBoxWidth(availableWidth, style);
        double contentWidth = Math.Max(1D, boxWidth - style.HorizontalInsets);
        if (!TryCollectFlexItems(element, contentWidth, style, depth, captureRunningElements: true, out List<FlexItem> items, out List<HtmlCssRunningStringAssignment> runningElementAssignments)) return false;
        using var container = EnterFormattingContainer();
        if (column) return TryLayoutColumnFlexContainer(element, containingWidth, style, depth, items, runningElementAssignments, pageBoundary, out block);

        return TryLayoutRowFlexContainer(element, containingWidth, style, depth, items, runningElementAssignments, continuationTarget, pageBoundary, out block);
    }

    private bool TryCollectFlexItems(
        IElement element,
        double containingWidth,
        HtmlRenderBoxStyle style,
        int depth,
        bool captureRunningElements,
        out List<FlexItem> items,
        out List<HtmlCssRunningStringAssignment> runningElementAssignments,
        bool registerOutOfFlowElements = true) {
        items = new List<FlexItem>();
        runningElementAssignments = new List<HtmlCssRunningStringAssignment>();
        int sourceIndex = 0;
        AddGeneratedFlexItem(element, HtmlPseudoElementKind.Before, containingWidth, style, ref sourceIndex, items);
        foreach (INode node in element.ChildNodes) {
            if (!TryAddFlexNode(node, containingWidth, style, depth + 1, ref sourceIndex, items,
                captureRunningElements ? runningElementAssignments : null, registerOutOfFlowElements)) return false;
        }
        AddGeneratedFlexItem(element, HtmlPseudoElementKind.After, containingWidth, style, ref sourceIndex, items);

        return true;
    }

    private bool TryLayoutRowFlexContainer(
        IElement element,
        double containingWidth,
        HtmlRenderBoxStyle style,
        int depth,
        List<FlexItem> items,
        IReadOnlyList<HtmlCssRunningStringAssignment> runningElementAssignments,
        IElement? continuationTarget,
        PagedFloatBoundary? pageBoundary,
        out HtmlRenderFlowBlock block) {
        if (TryGetProjectedParallelRegion(element, containingWidth, style, out block)) return true;
        double availableWidth = Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight);
        double boxWidth = ResolveBoxWidth(availableWidth, style);
        double contentWidth = Math.Max(1D, boxWidth - style.HorizontalInsets);
        if (style.UnsupportedColumnGap.Length > 0) {
            ReportUnsupportedFlexValue(element, "column-gap=" + style.UnsupportedColumnGap);
        }
        if (style.FlexWrap != "nowrap" && style.UnsupportedRowGap.Length > 0) {
            ReportUnsupportedFlexValue(element, "row-gap=" + style.UnsupportedRowGap);
        }
        List<FlexItem> orderedItems = items.OrderBy(item => item.Style.Order).ThenBy(item => item.SourceIndex).ToList();
        if (continuationTarget != null) {
            int continuationIndex = orderedItems.FindIndex(item =>
                item.Element != null && ContainsElementOrSelf(item.Element, continuationTarget));
            if (continuationIndex >= 0) orderedItems = orderedItems.Skip(continuationIndex).ToList();
        }
        double gap = orderedItems.Count > 1 ? style.ColumnGap : 0D;
        foreach (FlexItem item in orderedItems) {
            if (item.Element != null) item.Style = ResolveIntrinsicWidths(item.Element, item.Style, contentWidth, depth + 1);
            item.HasExplicitCrossSize = HasAuthoredHeight(item.Style);
            item.Basis = ResolveFlexBasis(item, contentWidth);
            item.AutomaticMinimumMainSize = ResolveFlexAutomaticMinimumWidth(item, contentWidth);
        }
        List<FlexLine> lines = CreateFlexLines(orderedItems, style.FlexWrap, contentWidth, gap, vertical: false);
        foreach (FlexLine line in lines) {
            double availableForItems = Math.Max(0D, contentWidth - gap * Math.Max(0, line.Items.Count - 1));
            ResolveFlexMainSizes(line.Items, availableForItems, vertical: false);
            foreach (FlexItem item in line.Items) {
                ApplyRowFlexMainSize(item);
                item.Block = StretchesRowFlexItem(item, style)
                    ? MeasureFlexItem(item, Math.Max(1D, item.MainSize), style, depth + 1, retainsPageBoundaries: true, out _)
                    : LayoutFlexItem(item, Math.Max(1D, item.MainSize), style, depth + 1);
            }

            line.CrossSize = line.Items.Count == 0 ? 0D : ResolveRowFlexLineCrossSize(line.Items, style);
        }

        double rowGap = lines.Count > 1 ? style.RowGap : 0D;
        double naturalCrossSize = lines.Sum(line => line.CrossSize) + rowGap * Math.Max(0, lines.Count - 1);
        double crossSize = ResolveFlexCrossSize(style, naturalCrossSize, boxWidth);
        ResolveFlexLineOffsets(lines, style, crossSize, rowGap, HtmlRenderStyleResolver.DescribeSource(element));
        foreach (FlexLine line in lines) {
            StretchFlexItems(line.Items, style, line.CrossSize, depth);
            ResolveFlexMainOffsets(line.Items, style, contentWidth, gap, (style.FlexDirection == "row-reverse") != IsRightToLeft(style), vertical: false, source: HtmlRenderStyleResolver.DescribeSource(element));
            foreach (FlexItem item in line.Items) {
                item.CrossOffset = ResolveFlexCrossOffset(item, style, line.CrossSize);
            }
        }

        if (pageBoundary.HasValue) {
            double contentYForBoundary = style.MarginTop + style.BorderTopWidth + style.PaddingTop;
            for (int pass = 0; pass < Math.Min(8, lines.Count + 2); pass++) {
                double[] previousLineOffsets = lines.Select(line => line.CrossOffset).ToArray();
                double[] previousLineSizes = lines.Select(line => line.CrossSize).ToArray();
                double[] previousItemOffsets = lines.SelectMany(line => line.Items.Select(item => item.CrossOffset)).ToArray();
                foreach (FlexLine line in lines) {
                    foreach (FlexItem item in line.Items) {
                        if (item.Element == null || !ContainsFloatingDescendant(item.Element, item.MainSize, item.Style, depth + 1)) continue;
                        if (!style.ExplicitHeight.HasValue && !item.HasExplicitCrossSize && item.Style.ExplicitHeight.HasValue) {
                            HtmlRenderBoxStyle autoHeight = item.Style.Clone();
                            autoHeight.ExplicitHeight = null;
                            item.Style = autoHeight;
                        }
                        item.Block = LayoutFlexItem(item, Math.Max(1D, item.MainSize), style, depth + 1,
                            pageBoundary.Value.Shift(contentYForBoundary + line.CrossOffset + item.CrossOffset));
                    }
                    line.CrossSize = line.Items.Count == 0 ? 0D : ResolveRowFlexLineCrossSize(line.Items, style);
                    if (style.FlexWrap == "nowrap") line.CrossSize = ResolveFlexCrossSize(style, line.CrossSize, boxWidth);
                    RestretchRowFlexSiblings(line.Items, style, line.CrossSize, depth,
                        pageBoundary.Value.Shift(contentYForBoundary + line.CrossOffset));
                    line.CrossSize = line.Items.Count == 0 ? 0D : ResolveRowFlexLineCrossSize(line.Items, style);
                }
                naturalCrossSize = lines.Sum(line => line.CrossSize) + rowGap * Math.Max(0, lines.Count - 1);
                crossSize = ResolveFlexCrossSize(style, naturalCrossSize, boxWidth);
                ResolveFlexLineOffsets(lines, style, crossSize, rowGap, HtmlRenderStyleResolver.DescribeSource(element));
                foreach (FlexLine line in lines) {
                    foreach (FlexItem item in line.Items) item.CrossOffset = ResolveFlexCrossOffset(item, style, line.CrossSize);
                }
                bool lineGeometryStable = lines.Select((line, index) => Math.Abs(line.CrossOffset - previousLineOffsets[index])
                        + Math.Abs(line.CrossSize - previousLineSizes[index]))
                    .All(change => change <= 0.0001D);
                double[] currentItemOffsets = lines.SelectMany(line => line.Items.Select(item => item.CrossOffset)).ToArray();
                if (lineGeometryStable && currentItemOffsets.Select((offset, index) =>
                        Math.Abs(offset - previousItemOffsets[index])).All(change => change <= 0.0001D)) break;
            }
        }

        // Overflowing lines can fall back to normal order, so the rows follow the resulting places.
        FlexLine[] orderedLines = lines.OrderBy(line => line.CrossOffset).ToArray();
        FlexItem[] parallelItems = orderedLines.SelectMany(line => line.Items).ToArray();
        ParallelItem[] parallel = orderedLines.SelectMany((line, row) => line.Items.Select(item => new ParallelItem(item, item.Block!, PageParallelItem(item.Block!), row, row + 1, item.CrossOffset,
            boundary => LayoutFlexItem(item, Math.Max(1D, item.MainSize), style, depth + 1, boundary)))).ToArray();
        bool independentItems = continuationTarget == null && RegisterParallelRegion(element, style,
            style.MarginTop + style.BorderTopWidth + style.PaddingTop, containingWidth,
            orderedLines.Select(line => new ParallelRow(line.CrossOffset, line.CrossSize, HasBoundedHeight(style) && lines.Count == 1)).ToArray(), parallel,
            ParallelRowKeeps(ResolveFlexLineRows(lines, 0D)), dropsGapsAtPageTop: true);
        DividedParallelRegion? divided = independentItems ? DivideParallelItems(element) : null;
        if (divided != null) {
            double below = crossSize - orderedLines.Max(line => line.CrossOffset + line.CrossSize);
            for (int item = 0; item < parallelItems.Length; item++) parallelItems[item].Block = divided.Items[item];
            for (int row = 0; row < orderedLines.Length; row++) {
                orderedLines[row].CrossOffset = divided.RowStarts[row];
                orderedLines[row].CrossSize = divided.RowEnds[row] - divided.RowStarts[row];
            }
            naturalCrossSize = crossSize = HasBoundedHeight(style) ? crossSize : Math.Max(divided.Shrinks ? 0D : crossSize, divided.RowEnds[divided.RowEnds.Length - 1] + Math.Max(0D, below));
        }

        double boxHeight = divided != null && !HasBoundedHeight(style) ? crossSize + style.VerticalInsets : ResolveBoxHeight(crossSize, boxWidth, style);
        double outerHeight = Math.Max(0.01D, style.MarginTop + boxHeight + style.MarginBottom);
        var visuals = new List<HtmlRenderVisual>();
        var positionedRunningStringAssignments = new List<HtmlCssRunningStringAssignment>();
        AddDividedBoxPaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element);
        double contentX = style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft;
        double contentY = style.MarginTop + style.BorderTopWidth + style.PaddingTop;
        var itemPaintLayers = new List<FlowPaintLayer>();
        foreach (FlexLine line in lines) {
            foreach (FlexItem item in line.Items) {
                if (item.Element != null) {
                    RecordNormalFlowPlacement(item.Element, element, item.MainOffset, line.CrossOffset + item.CrossOffset, item.Style);
                }
                itemPaintLayers.Add(new FlowPaintLayer(
                    item.Block!,
                    contentX + item.MainOffset,
                    contentY + line.CrossOffset + item.CrossOffset,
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

        (HtmlRenderFlowBlock Block, double RowY, double OffsetY)[] breakPlacements = lines.SelectMany(line =>
            line.Items.Select(item => (item.Block!, line.CrossOffset, item.CrossOffset))).ToArray();
        bool IsSafeRowBreak(double offset) => FilterSafeParallelBreaks(new[] { offset }, breakPlacements, contentY).Any();

        IEnumerable<double> breakOffsets = FilterSafeParallelBreaks(lines.SelectMany(line => line.Items.SelectMany(item =>
                // A flex item's zero offset is its entry, not content. Keep the row
                // boundary below, but do not strand the container's top border.
                item.Block!.BreakOffsets
                    .Where(offset => offset > 0.0001D)
                    .Select(offset => contentY + line.CrossOffset + item.CrossOffset + offset)))
            .Concat(style.FlexWrap == "nowrap"
                ? Array.Empty<double>()
                : lines.Skip(1).Select(line => contentY + line.CrossOffset))
            .Distinct()
            .OrderBy(offset => offset), breakPlacements, contentY);
        if (divided != null) breakOffsets = divided.PageEnds.Select(end => contentY + end);
        IEnumerable<HtmlRenderLineBreakGroup> lineBreakGroups = lines.SelectMany(line => line.Items.SelectMany(item =>
            item.Block!.LineBreakGroups.Select(group => group.Translate(contentY + line.CrossOffset + item.CrossOffset).WithInteriorBreaks())));
        IReadOnlyList<(FlexLine Line, FlexItem Item)> repeatingItems = ResolveRepeatableRowFlexItems(lines);
        var repeatingBlocks = new HashSet<HtmlRenderFlowBlock>(repeatingItems.Select(pair => pair.Item.Block!));
        IEnumerable<HtmlRenderContinuationGroup> continuationGroups = repeatingItems.SelectMany(pair =>
            pair.Item.Block!.ContinuationGroups.Select(group => group.Translate(
                contentX + pair.Item.MainOffset, contentY + pair.Line.CrossOffset + pair.Item.CrossOffset)));
        IEnumerable<HtmlRenderTrailingGroup> trailingGroups = repeatingItems.SelectMany(pair =>
            pair.Item.Block!.TrailingGroups.Where(group => pair.Item.CrossOffset + group.SourceEndsAt >= pair.Line.CrossSize - 0.0001D)
                .Where(group => pair.Line.Items.All(other => ReferenceEquals(other, pair.Item)
                    || other.CrossOffset + other.Block!.Height <= pair.Item.CrossOffset + group.ContentEndsAt + 0.0001D))
                .Select(group => group.Translate(
                    contentX + pair.Item.MainOffset, contentY + pair.Line.CrossOffset + pair.Item.CrossOffset)));
        IReadOnlyList<HtmlInlineBreakProgress> wrapLineProgress = style.FlexWrap == "wrap" && divided == null
            ? lines.Skip(1)
                .Where(line => line.Items.Count > 0 && line.Items[0].Element != null)
                .Select(line => new HtmlInlineBreakProgress(contentY + line.CrossOffset, 0, line.Items[0].Element))
                .ToList()
            : Array.Empty<HtmlInlineBreakProgress>();
        IReadOnlyList<HtmlInlineBreakProgress> continuationBreakProgress = divided != null ? Array.Empty<HtmlInlineBreakProgress>()
            : wrapLineProgress.Concat(ResolveWrappedFlexGapProgress(lines, style, contentY, rowGap)).Concat(
            lines.SelectMany(line => line.Items.SelectMany(item => item.Block!.InlineBreakProgress
                .Where(progress => (progress.IsBlockEntry || progress.IsBlockExit || progress.IsFlexGap)
                    && progress.PageStartDiscardableMargin > 0.0001D
                    && line.Items.All(other => ReferenceEquals(other, item) || !other.HasExplicitCrossSize
                        || other.CrossOffset + other.Block!.Height <= item.CrossOffset + progress.Offset + 0.0001D))
                .Select(progress => new HtmlInlineBreakProgress(
                    contentY + line.CrossOffset + item.CrossOffset + progress.Offset,
                    progress.LogicalCharacters, progress.OwnerElement, progress.IsBlockEntry,
                    progress.PageStartDiscardableMargin, progress.IsBlockExit, progress.IsFlexGap))))).ToList();
        var (rowItems, rowBounds) = ResolveFlexLineRows(lines, contentY);
        IReadOnlyList<HtmlRenderForcedBreak> forcedBreaks = ResolveParallelForcedBreaks(rowItems, rowBounds, out bool ignoredBreak, IsSafeRowBreak);
        if (divided != null) forcedBreaks = divided.ForcedBreaks(contentY);
        RecordRowFragmentation(element, ignoredBreak && !independentItems, lines.SelectMany(line => line.Items).All(item =>
            item.Block!.ContinuationGroups.Count == 0 && item.Block.TrailingGroups.Count == 0
            || repeatingBlocks.Contains(item.Block)), independentItems, lines.Count, outerHeight);
        // Prefer keeping a fitting flex row together when little page space
        // remains. This is a layout preference, not authored break-inside:avoid:
        // legal interior breaks may use substantial space on the current page.
        IEnumerable<HtmlRenderAvoidBreakRange> lineKeepRanges = _options.Mode == HtmlRenderMode.Paged
            && lines.Count > 0 && divided == null
            && lines.All(line => line.Items.All(item => item.Block!.ForcedBreaks.Count == 0))
            && forcedBreaks.All(item => item.Edge != HtmlRenderBreakEdge.Interior)
            && lines.All(line => line.Items.All(item => item.Element == null
                || !ContainsFloatingDescendant(item.Element, item.MainSize, item.Style, depth + 1)))
            ? new[] { new HtmlRenderAvoidBreakRange(contentY + lines.Min(line => line.CrossOffset),
                contentY + lines.Max(line => line.CrossOffset + line.CrossSize), Soft: true) }
            : Array.Empty<HtmlRenderAvoidBreakRange>();
        // A keep inherited from a child describes a break constraint, not
        // visible overflow. Only the clipped image bounds can extend the row.
        var rowClip = ParallelRowClip(style, boxWidth, boxHeight);
        var imageKeeps = divided != null ? Array.Empty<HtmlRenderAvoidBreakRange>() : ParallelImageKeeps(itemPaintLayers, rowClip).ToArray();
        IEnumerable<HtmlRenderAvoidBreakRange> itemKeepRanges = _options.Mode == HtmlRenderMode.Paged
            ? itemPaintLayers.SelectMany(layer => {
                HtmlRenderFlowBlock itemBlock = layer.Block;
                IEnumerable<HtmlRenderAvoidBreakRange> ranges = itemBlock.AvoidBreakRanges;
                if (itemBlock.AvoidBreakInsideScope != HtmlFragmentationScope.None)
                    ranges = ranges.Append(new HtmlRenderAvoidBreakRange(0D, itemBlock.Height, Scope: itemBlock.AvoidBreakInsideScope));
                return ranges.Select(range => range.Translate(layer.Y));
            })
            : Array.Empty<HtmlRenderAvoidBreakRange>();

        // An explicit flex height controls sibling placement, but visible child
        // paint can continue onto later printed pages.
        double pagedPaintExtent = outerHeight;
        if (_options.Mode == HtmlRenderMode.Paged && divided != null) {
            if (style.OverflowY == "visible") {
                foreach (FlowPaintLayer layer in itemPaintLayers) {
                    if (layer.Y + layer.Block.PagedPaintExtent <= pagedPaintExtent + 0.0001D) continue;
                    foreach (var bounds in ParallelPaintBounds(layer.Block.Visuals, imagesOnly: false)) {
                        var visible = rowClip.Intersect(new ParallelBounds(bounds.Left + layer.X, bounds.Top + layer.Y, bounds.Right + layer.X, bounds.Bottom + layer.Y));
                        if (!visible.IsEmpty) pagedPaintExtent = Math.Max(pagedPaintExtent, visible.Bottom);
                    }
                }
            }
        } else if (_options.Mode == HtmlRenderMode.Paged && (style.ExplicitHeight.HasValue
            || itemPaintLayers.Any(layer => layer.Block.PagedPaintExtent > layer.Block.Height + 0.0001D)) && style.OverflowY == "visible") {
            foreach (var bounds in ParallelPaintBounds(visuals, imagesOnly: false)) {
                var visible = rowClip.Intersect(bounds);
                if (!visible.IsEmpty) pagedPaintExtent = Math.Max(pagedPaintExtent, visible.Bottom);
            }
        }
        // A translated photo can straddle the bottom of an auto-height row.
        // Keep its visible tail in the paint extent without advancing siblings.
        if (style.OverflowY == "visible") {
            foreach (var range in imageKeeps) {
                if (range.Start < outerHeight && range.End > pagedPaintExtent) pagedPaintExtent = range.End;
            }
        }
        IReadOnlyList<HtmlRenderBreakRange> safeBreakRanges = CollectSafeParallelBreakRanges(
            itemPaintLayers.Select(layer => (layer.Block, layer.Y)), pagedPaintExtent,
            itemPaintLayers.SelectMany(layer => layer.Block.SafeBreakRanges.Select(range => range.Translate(layer.Y)))
                .Concat(AddedContainerHeight(contentY, crossSize, naturalCrossSize, lines.SelectMany(line => line.Items.Select(item =>
                    (item.Block!, contentY + line.CrossOffset + item.CrossOffset, item.Style.AutoHeightLayoutStretch))))));
        // Only the selected item can lend repeated groups to the shared cursor.
        // Preserve the discrete fallback for other repeated-table arrangements.
        safeBreakRanges = HtmlRenderBreakRange.Exclude(safeBreakRanges, itemPaintLayers
            .Where(layer => (layer.Block.ContinuationGroups.Count > 0 || layer.Block.TrailingGroups.Count > 0)
                && !repeatingBlocks.Contains(layer.Block))
            .Select(layer => new HtmlRenderBreakRange(layer.Y, layer.Y + layer.Block.PagedPaintExtent)));
        safeBreakRanges = ConstrainParallelPaintBreakRanges(safeBreakRanges, visuals);

        block = new HtmlRenderFlowBlock(
            containingWidth,
            outerHeight,
            visuals,
            style.BreakBefore,
            style.BreakAfter,
            style.AvoidBreakInside,
            HtmlRenderStyleResolver.DescribeSource(element),
            breakOffsets,
            lineBreakGroups: lineBreakGroups,
            continuationGroups: continuationGroups,
            trailingGroups: trailingGroups,
            pageName: style.PageName,
            runningStringAssignments: NormalizeRunningElementAssignmentOrder(
                PlaceDirectRunningElementAssignments(
                        runningElementAssignments,
                        lines.SelectMany(line => line.Items.Select(item =>
                            new RunningElementFlowAnchor(item.SourceIndex, contentY + line.CrossOffset + item.CrossOffset))),
                        contentY,
                        contentY + crossSize)
                    .Concat(itemPaintLayers.SelectMany(layer =>
                        layer.Block.RunningStringAssignments.Select(assignment => assignment.Translate(layer.Y))))
                    .Concat(positionedRunningStringAssignments),
                outerHeight),
            inlineBreakProgress: continuationBreakProgress,
            supportsInlineContinuationReflow: wrapLineProgress.Count > 0,
            avoidBreakRanges: lineKeepRanges.Concat(ResolveParallelRowKeepRanges(rowItems, rowBounds, forcedBreaks)).Concat(itemKeepRanges).Concat(imageKeeps),
            forcedBreaks: forcedBreaks,
            pagedPaintExtent: pagedPaintExtent,
            safeBreakRanges: divided != null ? Array.Empty<HtmlRenderBreakRange>() : safeBreakRanges) {
            FirstItemBaseline = ResolveFirstItemBaseline(lines.OrderBy(line => line.CrossOffset).Take(1).SelectMany(line => line.Items.OrderBy(item => IsRightToLeft(style) ? -item.MainOffset : item.MainOffset).Select(item =>
                (item, item.Block!, contentY + line.CrossOffset + item.CrossOffset))), style)
        };
        if (divided != null) KeepProjectedParallelRegion(element, containingWidth, style, block);
        else KeepColumnRows(element, containingWidth, style, block);
        return true;
    }

    private static IReadOnlyList<(FlexLine Line, FlexItem Item)> ResolveRepeatableRowFlexItems(IEnumerable<FlexLine> lines) {
        var repeating = new List<(FlexLine Line, FlexItem Item)>();
        foreach (FlexLine line in lines) {
            FlexItem[] candidates = line.Items.Where(item => item.Block!.ContinuationGroups.Count > 0
                || item.Block.TrailingGroups.Count > 0).ToArray();
            // The paginator advances a shared Y offset for a flex row. A repeated
            // group can own that offset only when it is the sole paged item and
            // reaches the line's end; parallel tables need independent slices.
            if (candidates.Length == 1
                && candidates[0].CrossOffset + candidates[0].Block!.Height >= line.CrossSize - 0.0001D) {
                repeating.Add((line, candidates[0]));
            }
        }
        return repeating;
    }

    private void ResolveFlexMainSizes(IReadOnlyList<FlexItem> items, double availableForItems, bool vertical) {
        if (items.Count == 0) return;
        // Minimum and maximum sizes count here: an item that they keep wider takes the room from the others.
        double free = availableForItems - items.Sum(item => ClampFlexMainSize(item, item.Basis, vertical));
        bool growing = free > 0.0001D;
        bool shrinking = free < -0.0001D;
        var unfrozen = new HashSet<FlexItem>(items);
        foreach (FlexItem item in items) {
            item.MainSize = ClampFlexMainSize(item, item.Basis, vertical);
            double factor = growing ? item.Style.FlexGrow : ResolveScaledShrinkFactor(item, vertical);
            bool constrainedAgainstGrowth = growing && item.MainSize + 0.0001D < item.Basis;
            bool constrainedAgainstShrink = shrinking && item.MainSize > item.Basis + 0.0001D;
            if (!growing && !shrinking || factor <= 0D || constrainedAgainstGrowth || constrainedAgainstShrink) {
                unfrozen.Remove(item);
            }
        }

        while (unfrozen.Count > 0) {
            double frozenTotal = items.Where(item => !unfrozen.Contains(item)).Sum(item => item.MainSize);
            double unfrozenBasisTotal = unfrozen.Sum(item => item.Basis);
            double remaining = availableForItems - frozenTotal - unfrozenBasisTotal;
            double maximumFactor = unfrozen.Max(item => growing ? item.Style.FlexGrow : item.Style.FlexShrink);
            if (maximumFactor <= 0D || double.IsNaN(maximumFactor) || double.IsInfinity(maximumFactor)) break;
            double factorTotal = unfrozen.Sum(item => {
                double normalized = (growing ? item.Style.FlexGrow : item.Style.FlexShrink) / maximumFactor;
                return growing ? normalized : normalized * ResolveFlexBaseSizeWithoutMargins(item, vertical);
            });
            if (factorTotal <= 0D) break;

            var newlyFrozen = new List<FlexItem>();
            foreach (FlexItem item in unfrozen) {
                double normalized = (growing ? item.Style.FlexGrow : item.Style.FlexShrink) / maximumFactor;
                double factor = growing ? normalized : normalized * ResolveFlexBaseSizeWithoutMargins(item, vertical);
                double proposed = item.Basis + remaining * factor / factorTotal;
                if (double.IsNaN(proposed) || double.IsInfinity(proposed)) proposed = item.Basis;
                double clamped = ClampFlexMainSize(item, proposed, vertical);
                item.MainSize = clamped;
                if (Math.Abs(clamped - proposed) > 0.0001D) newlyFrozen.Add(item);
            }

            if (newlyFrozen.Count == 0) break;
            foreach (FlexItem item in newlyFrozen) unfrozen.Remove(item);
        }
    }

    private static double ResolveScaledShrinkFactor(FlexItem item, bool vertical) =>
        item.Style.FlexShrink * ResolveFlexBaseSizeWithoutMargins(item, vertical);

    private static double ResolveFlexBaseSizeWithoutMargins(FlexItem item, bool vertical) =>
        Math.Max(0D, item.Basis - (vertical
            ? item.Style.MarginTop + item.Style.MarginBottom
            : item.Style.MarginLeft + item.Style.MarginRight));

    private double ClampFlexMainSize(FlexItem item, double value, bool vertical) {
        HtmlRenderBoxStyle style = item.Style;
        HtmlRenderBoxStyle insetStyle = ResolveFlexItemInsetStyle(item, style);
        double insets = vertical ? insetStyle.VerticalInsets : insetStyle.HorizontalInsets;
        double margins = vertical
            ? style.MarginTop + style.MarginBottom
            : style.MarginLeft + style.MarginRight;
        double nonContent = (style.BorderBox ? 0D : insets) + margins;
        // The limits of a form control that stretch already leave room for the padding and borders that it adds.
        double? declaredMinimum = vertical ? insetStyle.MinHeight : insetStyle.MinWidth;
        double? declaredMaximum = vertical ? insetStyle.MaxHeight : insetStyle.MaxWidth;
        double minimum = declaredMinimum.HasValue ? declaredMinimum.Value + nonContent
            : item.AutomaticMinimumMainSize;
        double maximum = declaredMaximum.HasValue ? declaredMaximum.Value + nonContent : double.PositiveInfinity;
        // Border-box dimensions cannot shrink below their padding and borders.
        return Math.Max(insets + margins, Math.Max(minimum, Math.Min(maximum, Math.Max(0D, value))));
    }

    /// <summary>The content height of a row container, which its height limits can raise above or cut below its lines.</summary>
    private static double ResolveFlexCrossSize(HtmlRenderBoxStyle style, double naturalCrossSize, double boxWidth) =>
        style.ExplicitHeight.HasValue || style.MinHeight.HasValue || style.MaxHeight.HasValue || style.AspectRatio.HasValue
            ? Math.Max(0D, ResolveBoxHeight(naturalCrossSize, boxWidth, style) - style.VerticalInsets)
            : naturalCrossSize;

    private static bool IsRightToLeft(HtmlRenderBoxStyle style) => string.Equals(style.Direction, "rtl", StringComparison.OrdinalIgnoreCase);

    /// <summary>The main axis alignment of a flex container. A column has no left or right, so these are its start.</summary>
    private static string ResolveFlexJustification(HtmlRenderBoxStyle style, bool vertical) {
        string value = WithoutUnsafe(style.JustifyContent);
        if (vertical) return value is "left" or "right" ? "start" : value;
        // The offsets of a row are measured from its left or right edge, while start and end follow the writing direction.
        return !IsRightToLeft(style) ? value : value switch { "start" => "right", "end" => "left", _ => value };
    }

    /// <summary>Flex items leave their container on either side by default, which is what "unsafe" asks for.</summary>
    private static string WithoutUnsafe(string value) =>
        value.StartsWith("unsafe ", StringComparison.Ordinal) ? value.Substring(7).TrimStart() : value;

    /// <summary>Stretch allocations retain their source height; start-aligned flows use their projected cross extent.</summary>
    private double ResolveRowFlexLineCrossSize(IReadOnlyList<FlexItem> items, HtmlRenderBoxStyle containerStyle) {
        bool retainsAllocation = items.Any(item => !item.HasExplicitCrossSize
            && !item.Style.MarginTopAuto && !item.Style.MarginBottomAuto
            && ResolveFlexAlignment(item.Style.AlignSelf, containerStyle.AlignItems) == "stretch");
        double crossSize = items.Max(item => retainsAllocation
            ? item.Block!.UnfragmentedHeight ?? item.Block.Height : item.Block!.Height);
        FlexItem[] aligned = items.Where(item => AlignsToBaseline(item, containerStyle)).ToArray();
        if (aligned.Length == 0) return crossSize;

        // Items that share a baseline can need more room than the tallest of them.
        double[] baselines = aligned.Select(item => ResolveItemBaseline(item, item.Block!)).ToArray();
        double above = baselines.Max();
        double extent = aligned.Select((item, index) => above - baselines[index] + item.Block!.Height).Max();
        for (int index = 0; index < aligned.Length; index++) {
            aligned[index].BaselineOffset = above - baselines[index];
            aligned[index].BaselineExtent = extent;
        }
        return Math.Max(crossSize, extent);
    }

    private static bool AlignsToBaseline(FlexItem item, HtmlRenderBoxStyle containerStyle) =>
        !item.Style.MarginTopAuto && !item.Style.MarginBottomAuto
        && ResolveFlexAlignment(item.Style.AlignSelf, containerStyle.AlignItems) == "baseline";

    private static bool StretchesRowFlexItem(FlexItem item, HtmlRenderBoxStyle containerStyle) =>
        !HasAuthoredHeight(item.Style) && !item.Style.MarginTopAuto && !item.Style.MarginBottomAuto
        && ResolveFlexAlignment(item.Style.AlignSelf, containerStyle.AlignItems) == "stretch";

    private void StretchFlexItems(IReadOnlyList<FlexItem> items, HtmlRenderBoxStyle containerStyle, double crossSize, int depth) {
        foreach (FlexItem item in items) {
            if (!StretchesRowFlexItem(item, containerStyle)) continue;
            double targetBoxHeight = Math.Max(0.01D, crossSize - item.Style.MarginTop - item.Style.MarginBottom);
            var stretchedStyle = item.Style.Clone();
            stretchedStyle.AutoHeightLayoutStretch = true;
            stretchedStyle.IntrinsicColumnHeightAllocation = HasMultiColumnLayout(item.Style)
                && Math.Abs(crossSize - (item.Block!.UnfragmentedHeight ?? item.Block.Height)) <= 0.0001D;
            stretchedStyle.ExplicitHeight = stretchedStyle.BorderBox
                ? targetBoxHeight
                : Math.Max(0.01D, targetBoxHeight - ResolveFlexItemInsetStyle(item, stretchedStyle).VerticalInsets);
            item.Style = stretchedStyle;
            item.Block = LayoutFlexItem(item, Math.Max(1D, item.MainSize), containerStyle, depth + 1);
        }
    }

    private void RestretchRowFlexSiblings(IReadOnlyList<FlexItem> items, HtmlRenderBoxStyle containerStyle,
        double crossSize, int depth, PagedFloatBoundary lineBoundary) {
        foreach (FlexItem item in items) {
            if (item.HasExplicitCrossSize || item.Element == null
                || item.Style.MarginTopAuto || item.Style.MarginBottomAuto
                || ResolveFlexAlignment(item.Style.AlignSelf, containerStyle.AlignItems) != "stretch"
                || Math.Abs(item.Block!.Height - crossSize) <= 0.0001D) continue;
            double targetBoxHeight = Math.Max(0.01D, crossSize - item.Style.MarginTop - item.Style.MarginBottom);
            HtmlRenderBoxStyle stretchedStyle = item.Style.Clone();
            stretchedStyle.AutoHeightLayoutStretch = true;
            stretchedStyle.IntrinsicColumnHeightAllocation = HasMultiColumnLayout(item.Style)
                && Math.Abs(crossSize - (item.Block!.UnfragmentedHeight ?? item.Block.Height)) <= 0.0001D;
            stretchedStyle.ExplicitHeight = stretchedStyle.BorderBox
                ? targetBoxHeight
                : Math.Max(0.01D, targetBoxHeight - ResolveFlexItemInsetStyle(item, stretchedStyle).VerticalInsets);
            item.Style = stretchedStyle;
            PagedFloatBoundary? siblingBoundary = ContainsFloatingDescendant(item.Element, item.MainSize,
                item.Style, depth + 1) ? lineBoundary.Shift(item.CrossOffset) : null;
            item.Block = LayoutFlexItem(item, Math.Max(1D, item.MainSize), containerStyle, depth + 1,
                siblingBoundary);
        }
    }

    private void ResolveFlexMainOffsets(IReadOnlyList<FlexItem> items, HtmlRenderBoxStyle style, double availableMainSize, double gap, bool reverse, bool vertical, string source) {
        if (items.Count == 0) return;
        double used = items.Sum(item => item.MainSize) + gap * Math.Max(0, items.Count - 1);
        double free = availableMainSize - used;
        double remaining = Math.Max(0D, free);
        int autoMarginCount = items.Sum(item => CountFlexMainAutoMargins(item.Style, vertical));
        if (autoMarginCount > 0 && remaining > 0D) {
            double autoMargin = remaining / autoMarginCount;
            double autoCursor = 0D;
            foreach (FlexItem item in items) {
                if (IsFlexMainLeadingMarginAuto(item.Style, vertical, reverse)) autoCursor += autoMargin;
                item.MainOffset = reverse ? availableMainSize - autoCursor - item.MainSize : autoCursor;
                autoCursor += item.MainSize;
                if (IsFlexMainTrailingMarginAuto(item.Style, vertical, reverse)) autoCursor += autoMargin;
                autoCursor += gap;
            }
            return;
        }

        ResolveJustification(ResolveFlexJustification(style, vertical), items.Count, free, gap, reverse, source, out double start, out double between);
        double cursor = start;
        foreach (FlexItem item in items) {
            item.MainOffset = reverse ? availableMainSize - cursor - item.MainSize : cursor;
            cursor += item.MainSize + between;
        }
    }

    private static int CountFlexMainAutoMargins(HtmlRenderBoxStyle style, bool vertical) => vertical
        ? (style.MarginTopAuto ? 1 : 0) + (style.MarginBottomAuto ? 1 : 0)
        : (style.MarginLeftAuto ? 1 : 0) + (style.MarginRightAuto ? 1 : 0);

    private static bool IsFlexMainLeadingMarginAuto(HtmlRenderBoxStyle style, bool vertical, bool reverse) {
        if (vertical) return reverse ? style.MarginBottomAuto : style.MarginTopAuto;
        return reverse ? style.MarginRightAuto : style.MarginLeftAuto;
    }

    private static bool IsFlexMainTrailingMarginAuto(HtmlRenderBoxStyle style, bool vertical, bool reverse) {
        if (vertical) return reverse ? style.MarginTopAuto : style.MarginBottomAuto;
        return reverse ? style.MarginLeftAuto : style.MarginRightAuto;
    }

    private void ResolveJustification(string value, int itemCount, double free, double gap, bool reverse, string source, out double start, out double between) {
        string normalized = value == "normal" ? "flex-start" : value;
        // Items larger than their container overflow it on both sides of a centre and before an end. Spacing never gets smaller.
        double remaining = normalized.StartsWith("space-", StringComparison.Ordinal) ? Math.Max(0D, free) : free;
        start = 0D;
        between = gap;
        switch (normalized) {
            case "flex-start":
                return;
            case "flex-end":
                start = remaining;
                return;
            case "start":
            case "left":
                start = reverse ? remaining : 0D;
                return;
            case "end":
            case "right":
                start = reverse ? 0D : remaining;
                return;
            case "center":
                start = remaining / 2D;
                return;
            case "space-between":
                if (itemCount > 1) between += remaining / (itemCount - 1D);
                return;
            case "space-around":
                if (itemCount > 0) {
                    double spacing = remaining / itemCount;
                    start = spacing / 2D;
                    between += spacing;
                }
                return;
            case "space-evenly":
                double even = remaining / (itemCount + 1D);
                start = even;
                between += even;
                return;
            default:
                _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.FlexValueUnsupported, "An unsupported justify-content value used flex-start.", OfficeDiagnosticSeverity.Warning, source, "justify-content=" + value);
                return;
        }
    }

    private double ResolveFlexCrossOffset(FlexItem item, HtmlRenderBoxStyle containerStyle, double crossSize) {
        string alignment = ResolveFlexAlignment(item.Style.AlignSelf, containerStyle.AlignItems);
        double remaining = crossSize - item.Block!.Height;
        if (item.Style.MarginTopAuto || item.Style.MarginBottomAuto) {
            remaining = Math.Max(0D, remaining);
            if (item.Style.MarginTopAuto && item.Style.MarginBottomAuto) return remaining / 2D;
            return item.Style.MarginTopAuto ? remaining : 0D;
        }
        bool reverse = containerStyle.FlexWrap == "wrap-reverse";
        if (alignment == "flex-end") return reverse ? 0D : remaining;
        if (alignment == "end") return remaining;
        if (alignment == "center") return remaining / 2D;
        if (alignment == "stretch" || alignment == "flex-start") return reverse ? remaining : 0D;
        if (alignment == "start") return 0D;
        if (alignment == "baseline") return item.BaselineOffset + (reverse ? Math.Max(0D, crossSize - item.BaselineExtent) : 0D);
        ReportUnsupportedFlexValue(item, "align-self=" + alignment);
        return 0D;
    }

    private static string ResolveFlexAlignment(string alignSelf, string alignItems) {
        string resolved = WithoutUnsafe(alignSelf == "auto" ? alignItems : alignSelf);
        return resolved == "normal" ? "stretch" : resolved == "first baseline" ? "baseline" : resolved;
    }

    private void ReportUnsupportedFlexValue(IElement element, string detail) {
        _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.FlexValueUnsupported, "A flex property value used a deterministic fallback.", OfficeDiagnosticSeverity.Warning, HtmlRenderStyleResolver.DescribeSource(element), detail);
    }

    private void ReportUnsupportedFlexValue(FlexItem item, string detail) {
        _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.FlexValueUnsupported, "A flex property value used a deterministic fallback.", OfficeDiagnosticSeverity.Warning, item.Source, detail);
    }

    private sealed class FlexItem {
        internal FlexItem(IElement element, HtmlRenderBoxStyle style, int sourceIndex) {
            Element = element;
            SourceElement = element;
            Style = style;
            SourceIndex = sourceIndex;
            Source = HtmlRenderStyleResolver.DescribeSource(element);
        }

        internal FlexItem(string text, IElement sourceElement, string source, string? link, HtmlRenderBoxStyle style, int sourceIndex, bool paintAnonymousBox) {
            AnonymousText = text;
            SourceElement = sourceElement;
            Source = source;
            Link = link;
            Style = style;
            SourceIndex = sourceIndex;
            PaintAnonymousBox = paintAnonymousBox;
        }

        internal IElement? Element { get; }
        internal IElement SourceElement { get; }
        internal string AnonymousText { get; } = string.Empty;
        internal string TextContent => Element?.TextContent ?? AnonymousText;
        internal string TagName => Element?.TagName.ToLowerInvariant() ?? string.Empty;
        internal string Source { get; }
        internal string? Link { get; }
        internal bool PaintAnonymousBox { get; }
        internal List<FlattenedSemanticPlacement> FlattenedSemanticPlacements { get; } = new List<FlattenedSemanticPlacement>();
        internal HtmlRenderBoxStyle Style { get; set; }
        /// <summary>The style the item inherits from, which is not the container's inside <c>display: contents</c>.</summary>
        internal HtmlRenderBoxStyle? ParentStyle { get; set; }
        internal int SourceIndex { get; }
        internal int? SemanticSourceOrder { get; set; }
        /// <summary>Distance that brings the item to the baseline it shares with its line, and the height those items need together.</summary>
        internal double BaselineOffset { get; set; }
        internal double BaselineExtent { get; set; }
        internal double Basis { get; set; }
        internal double AutomaticMinimumMainSize { get; set; }
        internal double MainSize { get; set; }
        internal double MainOffset { get; set; }
        internal double CrossBasis { get; set; }
        internal double InitialCrossSize { get; set; }
        internal double CrossOffset { get; set; }
        internal bool HasExplicitCrossSize { get; set; }
        internal HtmlRenderFlowBlock? Block { get; set; }
        /// <summary>The style a repeated measurement stood for, while <see cref="Block"/> carries only its size.</summary>
        internal HtmlRenderBoxStyle? SizeOnlyStyle { get; set; }
    }
}
