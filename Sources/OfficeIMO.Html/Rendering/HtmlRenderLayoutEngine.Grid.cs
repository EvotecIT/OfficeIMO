using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private bool TryLayoutGridContainer(
        IElement element,
        double containingWidth,
        HtmlRenderBoxStyle style,
        int depth,
        PagedFloatBoundary? pageBoundary,
        out HtmlRenderFlowBlock block) {
        block = null!;
        if (!TryCollectFlexItems(element, containingWidth, style, depth, captureRunningElements: true, out List<FlexItem> formattingItems, out List<HtmlCssRunningStringAssignment> runningElementAssignments)) return false;
        if (TryGetProjectedParallelRegion(element, containingWidth, style, out block)) return true;
        using var container = EnterFormattingContainer();
        string source = HtmlRenderStyleResolver.DescribeSource(element);
        double availableWidth = Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight);
        double boxWidth = ResolveBoxWidth(availableWidth, style);
        double contentWidth = Math.Max(1D, boxWidth - style.HorizontalInsets);
        if (style.UnsupportedColumnGap.Length > 0) ReportUnsupportedGridValue(source, "column-gap=" + style.UnsupportedColumnGap);
        if (style.UnsupportedRowGap.Length > 0) ReportUnsupportedGridValue(source, "row-gap=" + style.UnsupportedRowGap);

        double? declaredContentHeight = ResolveGridDeclaredContentHeight(style);
        bool usesColumnSubgrid = IsSubgridTrackList(style.GridTemplateColumns)
            && ReferenceEquals(_activeSubgridOwner, element)
            && _activeSubgridColumnSizes != null;
        double inheritedColumnGap = usesColumnSubgrid && _activeSubgridColumnSizes!.Count > 1
            ? style.ColumnGapWasSpecified ? style.ColumnGap : _activeSubgridColumnGap
            : 0D;
        List<GridTrack> columnTracks = usesColumnSubgrid
            ? ResolveColumnSubgridTrackSizes(_activeSubgridColumnSizes!, contentWidth, _activeSubgridColumnGap, inheritedColumnGap, style)
                .Select(size => GridTrack.Fixed(size, "subgrid"))
                .ToList()
            : ParseGridTracks(style.GridTemplateColumns, contentWidth, percentageReferenceIsDefinite: true, style, source, "grid-template-columns");
        bool authoredRowSubgrid = IsSubgridTrackList(style.GridTemplateRows);
        bool isRowSubgridOwner = authoredRowSubgrid && ReferenceEquals(_activeSubgridOwner, element);
        bool usesRowSubgrid = isRowSubgridOwner
            && _activeSubgridRowSizes != null;
        double inheritedRowGap = usesRowSubgrid && _activeSubgridRowSizes!.Count > 1
            ? style.RowGapWasSpecified ? style.RowGap : _activeSubgridRowGap
            : 0D;
        double inheritedRowExtent = usesRowSubgrid
            ? Math.Max(
                0D,
                _activeSubgridRowSizes!.Sum()
                    + _activeSubgridRowGap * Math.Max(0, _activeSubgridRowSizes!.Count - 1)
                    - style.VerticalInsets)
            : 0D;
        List<GridTrack> rowTracks = usesRowSubgrid
            ? ResolveRowSubgridTrackSizes(_activeSubgridRowSizes!, declaredContentHeight ?? inheritedRowExtent, _activeSubgridRowGap, inheritedRowGap, style)
                .Select(size => GridTrack.Fixed(size, "subgrid"))
                .ToList()
            : isRowSubgridOwner
                ? new List<GridTrack>()
                : ParseGridTracks(
                    style.GridTemplateRows,
                    declaredContentHeight ?? 0D,
                    declaredContentHeight.HasValue,
                    style,
                    source,
                    "grid-template-rows");
        bool isNaturalSubgrid = usesRowSubgrid && ReferenceEquals(_naturalSubgrid, element);
        if (isNaturalSubgrid) rowTracks[rowTracks.Count - 1] = GridTrack.Auto("subgrid");
        IReadOnlyDictionary<string, GridAreaDefinition> areas = ParseGridTemplateAreas(style.GridTemplateAreas, source, out int areaRowCount, out int areaColumnCount);
        IReadOnlyDictionary<string, int> columnLineNames = ParseGridLineNames(
            style.GridTemplateColumns,
            usesColumnSubgrid ? columnTracks.Count + 1 : (int?)null,
            usesColumnSubgrid ? _activeSubgridColumnLineNames : null);
        IReadOnlyDictionary<string, int> rowLineNames = ParseGridLineNames(
            style.GridTemplateRows,
            usesRowSubgrid ? rowTracks.Count + 1 : isRowSubgridOwner ? _activeSubgridRowLineCount : null,
            isRowSubgridOwner ? _activeSubgridRowLineNames : null);
        int explicitColumnCount = Math.Max(columnTracks.Count, areaColumnCount);
        int explicitRowCount = Math.Max(Math.Max(rowTracks.Count, areaRowCount),
            isRowSubgridOwner ? Math.Max(0, (_activeSubgridRowLineCount ?? 1) - 1) : 0);
        columnLineNames = AddGridAreaLineNames(columnLineNames, areas, rows: false);
        rowLineNames = AddGridAreaLineNames(rowLineNames, areas, rows: true);
        List<GridItem> items = PlaceGridItems(formattingItems, explicitColumnCount, explicitRowCount, style, source, columnLineNames, rowLineNames,
            out int columnCount, out int rowCount, out int leadingColumnCount, out int leadingRowCount,
            allowImplicitColumns: !usesColumnSubgrid, allowImplicitRows: !isRowSubgridOwner);
        PrependImplicitGridTracks(columnTracks, leadingColumnCount, style.GridAutoColumns, contentWidth, true, style, source, "grid-auto-columns");
        PrependImplicitGridTracks(rowTracks, leadingRowCount, style.GridAutoRows, declaredContentHeight ?? 0D, declaredContentHeight.HasValue, style, source, "grid-auto-rows");
        columnLineNames = OffsetGridLineNames(columnLineNames, leadingColumnCount);
        rowLineNames = OffsetGridLineNames(rowLineNames, leadingRowCount);
        if (usesColumnSubgrid) {
            ClampSubgridPlacements(items, columnTracks.Count, rows: false);
            columnCount = columnTracks.Count;
        }
        if (usesRowSubgrid) {
            ClampSubgridPlacements(items, rowTracks.Count, rows: true);
            rowCount = rowTracks.Count;
        }
        CollapseEmptyAutoFitColumns(style, items, columnTracks, ref columnCount);
        rowCount = Math.Max(rowCount, Math.Max(1, areaRowCount));
        EnsureGridTrackCount(columnTracks, columnCount, style.GridAutoColumns, contentWidth, percentageReferenceIsDefinite: true, style, source, "grid-auto-columns");
        double columnGap = columnCount > 1
            ? usesColumnSubgrid && !style.ColumnGapWasSpecified ? _activeSubgridColumnGap : style.ColumnGap
            : 0D;
        List<double> columnSizes = ResolveGridTrackSizes(columnTracks, items, contentWidth, columnGap, columnLineNames, rowLineNames, IsRightToLeft(style), depth);
        GridAxisLayout columns = ResolveGridAxisLayout(columnTracks, columnSizes, contentWidth, columnGap, style.JustifyContent, source, "justify-content");

        // A subgrid without a gap of its own has the one around it, also while its rows are still measured.
        double usedRowGap = isRowSubgridOwner && !style.RowGapWasSpecified ? _activeSubgridRowGap : style.RowGap;
        foreach (GridItem item in items) {
            CheckCancellation();
            double cellWidth = columns.SpanSize(item.Column, item.ColumnSpan);
            ApplyInitialGridItemWidth(item, style, cellWidth, depth + 1);
            item.Block = LayoutGridItem(item, Math.Max(1D, cellWidth), style, depth + 1, columns, columnLineNames, rowLineNames: rowLineNames, measuredRowGap: usedRowGap);
        }

        EnsureGridTrackCount(
            rowTracks,
            rowCount,
            style.GridAutoRows,
            declaredContentHeight ?? 0D,
            declaredContentHeight.HasValue,
            style,
            source,
            "grid-auto-rows");
        double rowGap = rowCount > 1 ? usedRowGap : 0D;
        List<double> rowSizes = ResolveGridRowsWithSubgridContributions(rowTracks, items, rowGap, declaredContentHeight);
        List<double>? intrinsicRowSizes = null;
        if (!declaredContentHeight.HasValue && rowTracks.Any(track => track.Kind == GridTrackKind.Fraction)) {
            intrinsicRowSizes = rowSizes.ToList();
            ShareNaturalGridFractions(rowTracks, rowSizes);
        }
        if (isRowSubgridOwner && !usesRowSubgrid) {
            _measuredRowSubgridRows[element] = MeasureRowSubgridContribution(rowSizes, style);
        }
        double naturalContentHeight = rowSizes.Sum() + rowGap * Math.Max(0, rowCount - 1);
        double boxHeight = ResolveBoxHeight(naturalContentHeight, boxWidth, style);
        double contentHeight = Math.Max(0D, boxHeight - style.VerticalInsets);
        if (intrinsicRowSizes != null && Math.Abs(contentHeight - naturalContentHeight) > 0.0001D) {
            // Rows in fractions share the height that a minimum or maximum height leaves, but keep their content.
            rowSizes = intrinsicRowSizes;
            DistributeGridFractions(rowTracks, rowSizes, Math.Max(0D, contentHeight - rowGap * Math.Max(0, rowCount - 1)));
            naturalContentHeight = rowSizes.Sum() + rowGap * Math.Max(0, rowCount - 1);
        }
        GridAxisLayout rows = ResolveGridAxisLayout(rowTracks, rowSizes, contentHeight, rowGap, style.AlignContent, source, "align-content");
        RecordGridPositionedContainingRects(
            element,
            style,
            contentWidth,
            contentHeight,
            columns,
            rows,
            columnLineNames,
            rowLineNames,
            explicitColumnCount,
            explicitRowCount,
            leadingColumnCount,
            leadingRowCount);

        foreach (GridItem item in items) {
            CheckCancellation();
            double cellWidth = columns.SpanSize(item.Column, item.ColumnSpan);
            double cellHeight = rows.SpanSize(item.Row, item.RowSpan);
            ApplyFinalGridItemSize(item, style, cellWidth, cellHeight, stretches: !isNaturalSubgrid);
            item.Block = LayoutGridItem(item, Math.Max(1D, cellWidth), style, depth + 1, columns, columnLineNames, rows, rowLineNames);
            item.OffsetX = ResolveGridHorizontalOffset(item, style, cellWidth);
            // The first column of a right-to-left grid is at the right edge.
            if (IsRightToLeft(style)) item.OffsetX += contentWidth - 2D * columns.Positions[item.Column] - cellWidth;
        }
        ResolveGridVerticalOffsets(items, style, rows);

        // The rows of a subgrid are those of the grid around it.
        if (usesRowSubgrid) _subgridRowTops[element] = rows.Positions.Select(position => style.MarginTop + style.BorderTopWidth + style.PaddingTop + position).ToArray();
        bool independentItems = !usesRowSubgrid && !isRowSubgridOwner && RegisterParallelRegion(element, style,
            style.MarginTop + style.BorderTopWidth + style.PaddingTop, containingWidth,
            rows.Sizes.Select((size, row) => new ParallelRow(rows.Positions[row], size, rowTracks[row].Kind == GridTrackKind.Fixed)).ToArray(),
            items.Select(item => new ParallelItem(item.Item, item.Block!, PageParallelItem(item.Block!), item.Row, item.Row + item.RowSpan, item.OffsetY,
                _ => LayoutGridItem(item, Math.Max(1D, columns.SpanSize(item.Column, item.ColumnSpan)), style, depth + 1,
                    columns, columnLineNames, rows, rowLineNames))).ToArray(),
            ParallelRowKeeps((items.Select(item => (item.Block!, rows.Positions[item.Row] + item.OffsetY, item.Row, item.Row + item.RowSpan)).ToArray(),
                rows.Sizes.Select((size, row) => (rows.Positions[row], rows.Positions[row] + size)).ToArray())), dropsGapsAtPageTop: false);
        DividedParallelRegion? divided = independentItems ? DivideParallelItems(element) : null;
        if (divided != null) {
            for (int item = 0; item < items.Count; item++) items[item].Block = divided.Items[item];
            double below = Math.Max(0D, contentHeight - rows.Positions[rowCount - 1] - rows.Sizes[rowCount - 1]);
            rows = new GridAxisLayout(divided.RowStarts, divided.RowEnds, rows.Between);
            if (!HasBoundedHeight(style)) {
                contentHeight = Math.Max(divided.Shrinks ? 0D : contentHeight, divided.RowEnds[rowCount - 1] + below);
                boxHeight = contentHeight + style.VerticalInsets;
            }
            naturalContentHeight = contentHeight;
            RecordGridPositionedContainingRects(element, style, contentWidth, contentHeight, columns, rows,
                columnLineNames, rowLineNames, explicitColumnCount, explicitRowCount, leadingColumnCount, leadingRowCount);
        }

        double outerHeight = Math.Max(0.01D, style.MarginTop + boxHeight + style.MarginBottom);
        var visuals = new List<HtmlRenderVisual>();
        var positionedRunningStringAssignments = new List<HtmlCssRunningStringAssignment>();
        AddDividedBoxPaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element);
        double contentX = style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft;
        double contentY = style.MarginTop + style.BorderTopWidth + style.PaddingTop;
        var itemPaintLayers = new List<FlowPaintLayer>();
        foreach (GridItem item in items) {
            CheckCancellation();
            double itemX = contentX + columns.Positions[item.Column] + item.OffsetX;
            double itemY = contentY + rows.Positions[item.Row] + item.OffsetY;
            if (item.Item.Element != null) {
                RecordNormalFlowPlacement(
                    item.Item.Element,
                    element,
                    columns.Positions[item.Column] + item.OffsetX,
                    rows.Positions[item.Row] + item.OffsetY,
                    item.Item.Style);
            }
            itemPaintLayers.Add(new FlowPaintLayer(item.Block!, itemX, itemY, itemPaintLayers.Count));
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

        var itemsInRow = new int[rowCount];
        var spansRowStart = new bool[rowCount];
        foreach (GridItem item in items) {
            for (int row = item.Row; row < item.Row + item.RowSpan; row++) {
                itemsInRow[row]++;
                spansRowStart[row] |= row > item.Row;
            }
        }
        IEnumerable<double> rowBreakOffsets = Enumerable.Range(1, Math.Max(0, rowCount - 1))
            .Where(boundary => !spansRowStart[boundary])
            .Select(boundary => contentY + rows.Positions[boundary]);
        // Every participating item must permit an interior cut. Restricting cuts
        // to rows with one item forces oversized shared rows through arbitrary
        // coordinates, which can bisect and omit an otherwise ordinary text line.
        IEnumerable<double> itemBreakOffsets = items.SelectMany(item => item.Block!.BreakOffsets
            .Where(offset => offset > 0.0001D)
            .Select(offset => contentY + rows.Positions[item.Row] + item.OffsetY + offset));
        IEnumerable<double> breakOffsets = rowBreakOffsets.Concat(itemBreakOffsets).Distinct().OrderBy(offset => offset);
        if (_options.Mode == HtmlRenderMode.Paged)
            breakOffsets = FilterSafeParallelBreaks(breakOffsets,
                items.Select(item => (item.Block!, rows.Positions[item.Row], item.OffsetY)), contentY, "grid shared-row fragmentation");
        if (divided != null) breakOffsets = divided.PageEnds.Select(end => contentY + end);
        IEnumerable<HtmlRenderLineBreakGroup> lineBreakGroups = items.SelectMany(item =>
            item.Block!.LineBreakGroups.Select(group => group.Translate(
                contentY + rows.Positions[item.Row] + item.OffsetY).WithInteriorBreaks()));
        IEnumerable<HtmlRenderAvoidBreakRange> itemKeepRanges = items.SelectMany(item => {
            HtmlRenderFlowBlock itemBlock = item.Block!;
            IEnumerable<HtmlRenderAvoidBreakRange> ranges = itemBlock.AvoidBreakRanges;
            if (itemBlock.AvoidBreakInsideScope != HtmlFragmentationScope.None)
                ranges = ranges.Append(new HtmlRenderAvoidBreakRange(0D, itemBlock.Height, Scope: itemBlock.AvoidBreakInsideScope));
            return ranges.Select(range => range.Translate(contentY + rows.Positions[item.Row] + item.OffsetY));
        });
        var rowItems = items.Select(item =>
            (item.Block!, contentY + rows.Positions[item.Row] + item.OffsetY, item.Row, item.Row + item.RowSpan)).ToArray();
        var rowBounds = Enumerable.Range(0, rowCount).Select(row =>
            (contentY + rows.Positions[row], contentY + rows.Positions[row] + rows.Sizes[row])).ToArray();
        IReadOnlyList<HtmlRenderForcedBreak> forcedBreaks = ResolveParallelForcedBreaks(rowItems, rowBounds, out bool ignoredBreak);
        if (divided != null) forcedBreaks = divided.ForcedBreaks(contentY);
        if (divided == null) itemKeepRanges = itemKeepRanges.Concat(ResolveParallelRowKeepRanges(rowItems, rowBounds, forcedBreaks));
        // An item alone in its row can repeat its table header and footer without moving a neighbor.
        var repeatingItems = new HashSet<GridItem>(items.Where(item => (item.Block!.ContinuationGroups.Count > 0 || item.Block.TrailingGroups.Count > 0)
            && item.RowSpan == 1 && (isNaturalSubgrid || item.OffsetY + item.Block.Height >= rows.Sizes[item.Row] - 0.0001D)
            && itemsInRow[item.Row] == 1));
        var repeatingBlocks = new HashSet<HtmlRenderFlowBlock>(repeatingItems.Select(item => item.Block!));
        RecordRowFragmentation(element, ignoredBreak && !independentItems, items.All(item => repeatingItems.Contains(item)
            || item.Block!.ContinuationGroups.Count == 0 && item.Block.TrailingGroups.Count == 0), independentItems, rowCount, outerHeight);
        IReadOnlyList<HtmlRenderBreakRange> safeBreakRanges = CollectSafeParallelBreakRanges(
            itemPaintLayers.Select(layer => (layer.Block, layer.Y)), outerHeight,
            sourceRanges: EnumerateUnfragmentedAllocationBreakRanges(itemPaintLayers, outerHeight)
                .Concat(AddedContainerHeight(contentY, contentHeight, naturalContentHeight, items.Select(item =>
                    (item.Block!, contentY + rows.Positions[item.Row] + item.OffsetY, item.Item.Style.AutoHeightLayoutStretch)))));
        // Other unprojected items do not lend repeat reservations to this shared
        // cursor. Keep those table arrangements on their discrete fallback.
        safeBreakRanges = HtmlRenderBreakRange.Exclude(safeBreakRanges, itemPaintLayers
            .Where(layer => (layer.Block.ContinuationGroups.Count > 0 || layer.Block.TrailingGroups.Count > 0)
                && !repeatingBlocks.Contains(layer.Block))
            .Select(layer => new HtmlRenderBreakRange(layer.Y, layer.Y + layer.Block.PagedPaintExtent)));
        if (isNaturalSubgrid) safeBreakRanges = HtmlRenderBreakRange.Normalize(safeBreakRanges.Concat(EmptySubgridRowEnds(element, rowItems, rowBounds)), outerHeight);
        else if (usesRowSubgrid) safeBreakRanges = HtmlRenderBreakRange.Normalize(safeBreakRanges.Concat(EmptySubgridEnd(rowItems, outerHeight)), outerHeight);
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
            continuationGroups: repeatingItems.SelectMany(item => (isNaturalSubgrid ? HeadersAbovePaint(item.Block!) : item.Block!.ContinuationGroups).Select(group => group.Translate(
                contentX + columns.Positions[item.Column] + item.OffsetX, contentY + rows.Positions[item.Row] + item.OffsetY))),
            trailingGroups: repeatingItems.SelectMany(item => item.Block!.TrailingGroups.Select(group => group.Translate(
                contentX + columns.Positions[item.Column] + item.OffsetX, contentY + rows.Positions[item.Row] + item.OffsetY))),
            avoidBreakRanges: itemKeepRanges,
            pageName: style.PageName,
            runningStringAssignments: NormalizeRunningElementAssignmentOrder(
                PlaceDirectRunningElementAssignments(
                        runningElementAssignments,
                        items.Select(item => new RunningElementFlowAnchor(
                            item.Item.SourceIndex,
                            contentY + rows.Positions[item.Row] + item.OffsetY)),
                        contentY,
                        contentY + contentHeight)
                    .Concat(itemPaintLayers.SelectMany(layer =>
                        layer.Block.RunningStringAssignments.Select(assignment => assignment.Translate(layer.Y))))
                    .Concat(positionedRunningStringAssignments),
                outerHeight),
            forcedBreaks: forcedBreaks,
            pagedPaintExtent: _options.Mode == HtmlRenderMode.Paged && style.OverflowY == "visible" && itemPaintLayers.Count > 0
                ? Math.Max(outerHeight, itemPaintLayers.Max(layer => layer.Y + layer.Block.PagedPaintExtent)) : null,
            safeBreakRanges: divided != null ? Array.Empty<HtmlRenderBreakRange>() : safeBreakRanges) {
            FirstItemBaseline = ResolveFirstItemBaseline(items.GroupBy(item => item.Row).OrderBy(row => row.Key).Take(1)
                .SelectMany(row => row.OrderBy(item => item.Column).Select(item =>
                    (item.Item, item.Block!, contentY + rows.Positions[item.Row] + item.OffsetY))), style)
        };
        if (divided != null) KeepProjectedParallelRegion(element, containingWidth, style, block);
        else KeepColumnRows(element, containingWidth, style, block);
        return true;
    }

    private static void ClampSubgridPlacements(IReadOnlyList<GridItem> items, int trackCount, bool rows) {
        if (trackCount <= 0) return;
        foreach (GridItem item in items) {
            int start = rows ? item.Row : item.Column;
            int span = rows ? item.RowSpan : item.ColumnSpan;
            int end = Math.Min(trackCount, Math.Max(1, start + span));
            start = Math.Min(trackCount - 1, Math.Max(0, start));
            if (end <= start) end = start + 1;
            if (rows) {
                item.Row = start;
                item.RowSpan = end - start;
            } else {
                item.Column = start;
                item.ColumnSpan = end - start;
            }
        }
    }

    private static IReadOnlyList<double> ResolveColumnSubgridTrackSizes(
        IReadOnlyList<double> inheritedSizes,
        double contentWidth,
        double parentGap,
        double subgridGap,
        HtmlRenderBoxStyle style) {
        var sizes = inheritedSizes.Select(size => Math.Max(0D, size)).ToList();
        if (sizes.Count == 0) return sizes;

        double start = style.BorderLeftWidth + style.PaddingLeft, end = style.BorderRightWidth + style.PaddingRight;
        if (IsRightToLeft(style)) (start, end) = (end, start);
        if (sizes.Count == 1) {
            sizes[0] -= start + end;
        } else {
            double halfGapDifference = (parentGap - subgridGap) / 2D;
            sizes[0] += halfGapDifference - start;
            sizes[sizes.Count - 1] += halfGapDifference - end;
            for (int index = 1; index < sizes.Count - 1; index++) sizes[index] += halfGapDifference * 2D;
        }
        for (int index = 0; index < sizes.Count; index++) sizes[index] = Math.Max(0D, sizes[index]);

        double targetTrackWidth = Math.Max(0D, contentWidth - subgridGap * Math.Max(0, sizes.Count - 1));
        double adjustment = targetTrackWidth - sizes.Sum();
        if (adjustment > 0.000001D) {
            sizes[0] += adjustment / 2D;
            sizes[sizes.Count - 1] += adjustment - adjustment / 2D;
            return sizes;
        }

        double remaining = -adjustment;
        for (int offset = 0; remaining > 0.000001D && offset < sizes.Count; offset++) {
            int left = offset;
            int right = sizes.Count - 1 - offset;
            remaining = ReduceSubgridEdgeTrack(sizes, left, remaining);
            if (remaining > 0.000001D && right != left) remaining = ReduceSubgridEdgeTrack(sizes, right, remaining);
        }
        return sizes;
    }

    private static double ReduceSubgridEdgeTrack(IList<double> sizes, int index, double requested) {
        double applied = Math.Min(Math.Max(0D, requested), sizes[index]);
        sizes[index] -= applied;
        return requested - applied;
    }

    private static IReadOnlyList<double> ResolveRowSubgridTrackSizes(
        IReadOnlyList<double> inheritedSizes,
        double contentHeight,
        double parentGap,
        double subgridGap,
        HtmlRenderBoxStyle style) {
        var sizes = inheritedSizes.Select(size => Math.Max(0D, size)).ToList();
        if (sizes.Count == 0) return sizes;
        if (sizes.Count == 1) {
            sizes[0] -= style.BorderTopWidth + style.PaddingTop + style.BorderBottomWidth + style.PaddingBottom;
        } else {
            double halfGapDifference = (parentGap - subgridGap) / 2D;
            sizes[0] += halfGapDifference - style.BorderTopWidth - style.PaddingTop;
            sizes[sizes.Count - 1] += halfGapDifference - style.BorderBottomWidth - style.PaddingBottom;
            for (int index = 1; index < sizes.Count - 1; index++) sizes[index] += halfGapDifference * 2D;
        }
        for (int index = 0; index < sizes.Count; index++) sizes[index] = Math.Max(0D, sizes[index]);

        double targetTrackHeight = Math.Max(0D, contentHeight - subgridGap * Math.Max(0, sizes.Count - 1));
        double adjustment = targetTrackHeight - sizes.Sum();
        if (adjustment > 0.000001D && style.AutoHeightLayoutStretch) {
            // A subgrid that grows with its row keeps the places of the rows inside.
            sizes[sizes.Count - 1] += adjustment;
            return sizes;
        }
        if (adjustment > 0.000001D) {
            sizes[0] += adjustment / 2D;
            sizes[sizes.Count - 1] += adjustment - adjustment / 2D;
            return sizes;
        }
        double remaining = -adjustment;
        for (int offset = 0; remaining > 0.000001D && offset < sizes.Count; offset++) {
            int top = offset;
            int bottom = sizes.Count - 1 - offset;
            remaining = ReduceSubgridEdgeTrack(sizes, top, remaining);
            if (remaining > 0.000001D && bottom != top) remaining = ReduceSubgridEdgeTrack(sizes, bottom, remaining);
        }
        return sizes;
    }

    private HtmlRenderFlowBlock LayoutGridItem(
        GridItem item,
        double containingWidth,
        HtmlRenderBoxStyle parentStyle,
        int depth,
        GridAxisLayout columns,
        IReadOnlyDictionary<string, int> columnLineNames,
        GridAxisLayout? rows = null,
        IReadOnlyDictionary<string, int>? rowLineNames = null,
        double measuredRowGap = 0D) {
        IElement? previousOwner = _activeSubgridOwner;
        IReadOnlyList<double>? previousSizes = _activeSubgridColumnSizes;
        IReadOnlyDictionary<string, int>? previousLineNames = _activeSubgridColumnLineNames;
        double previousGap = _activeSubgridColumnGap;
        IReadOnlyList<double>? previousRowSizes = _activeSubgridRowSizes;
        IReadOnlyDictionary<string, int>? previousRowLineNames = _activeSubgridRowLineNames;
        int? previousRowLineCount = _activeSubgridRowLineCount;
        double previousRowGap = _activeSubgridRowGap;
        try {
            _activeSubgridOwner = item.Item.Element;
            double[] inheritedColumns = SliceGridTracks(columns.Sizes, item.Column, item.ColumnSpan);
            bool opposite = IsRightToLeft(item.Item.Style) != IsRightToLeft(parentStyle);
            if (opposite) Array.Reverse(inheritedColumns);
            _activeSubgridColumnSizes = inheritedColumns;
            _activeSubgridColumnLineNames = InheritSubgridColumnNames(columnLineNames, item, opposite);
            _activeSubgridColumnGap = columns.Between;
            _activeSubgridRowSizes = rows == null ? null : ExtendSubgridRows(item.Item.Element, SliceGridTracks(rows.Sizes, item.Row, item.RowSpan));
            _activeSubgridRowLineNames = rowLineNames == null
                ? null
                : rowLineNames.Where(pair => pair.Value >= item.Row && pair.Value <= item.Row + item.RowSpan)
                    .ToDictionary(pair => pair.Key, pair => pair.Value - item.Row, StringComparer.Ordinal);
            _activeSubgridRowLineCount = item.RowSpan + 1;
            _activeSubgridRowGap = rows?.Between ?? measuredRowGap;
            // A subgrid also takes its tracks from this grid and reports its rows back.
            bool subgrid = item.Item.Style.Display is "grid" or "inline-grid"
                && (IsSubgridTrackList(item.Item.Style.GridTemplateColumns) || IsSubgridTrackList(item.Item.Style.GridTemplateRows));
            return rows == null && !subgrid
                ? MeasureFlexItem(item.Item, containingWidth, parentStyle, depth, retainsPageBoundaries: true, out _)
                : LayoutFlexItem(item.Item, containingWidth, parentStyle, depth);
        } finally {
            _activeSubgridOwner = previousOwner;
            _activeSubgridColumnSizes = previousSizes;
            _activeSubgridColumnLineNames = previousLineNames;
            _activeSubgridColumnGap = previousGap;
            _activeSubgridRowSizes = previousRowSizes;
            _activeSubgridRowLineNames = previousRowLineNames;
            _activeSubgridRowLineCount = previousRowLineCount;
            _activeSubgridRowGap = previousRowGap;
        }
    }

    /// <summary>The column lines of a grid as its subgrid counts them, which is from the other side in the opposite direction.</summary>
    private static Dictionary<string, int> InheritSubgridColumnNames(IReadOnlyDictionary<string, int> names, GridItem item, bool opposite) =>
        names.Where(pair => pair.Value >= item.Column && pair.Value <= item.Column + item.ColumnSpan)
            .ToDictionary(pair => pair.Key, pair => opposite ? item.Column + item.ColumnSpan - pair.Value : pair.Value - item.Column, StringComparer.Ordinal);

    private double? ResolveGridDeclaredContentHeight(HtmlRenderBoxStyle style) {
        if (!style.ExplicitHeight.HasValue) return null;
        return style.BorderBox
            ? Math.Max(0D, style.ExplicitHeight.Value - style.VerticalInsets)
            : Math.Max(0D, style.ExplicitHeight.Value);
    }

    /// <summary>Reads the tracks of one item directly, because Skip walks all earlier rows on some frameworks.</summary>
    private static T[] SliceGridTracks<T>(IReadOnlyList<T> tracks, int start, int count) {
        var slice = new T[Math.Max(0, Math.Min(count, tracks.Count - start))];
        for (int index = 0; index < slice.Length; index++) slice[index] = tracks[start + index];
        return slice;
    }

    private static List<double> ResolveNaturalGridRows(
        IReadOnlyList<GridTrack> tracks,
        IReadOnlyList<GridItem> items,
        double gap,
        double? declaredContentHeight) {
        var sizes = tracks.Select(track => track.Kind == GridTrackKind.Fixed ? Math.Max(track.Value, track.Minimum) : track.Minimum).ToList();
        foreach (GridItem item in items.OrderBy(item => item.RowSpan)) {
            double required = item.Block!.UnfragmentedHeight ?? item.Block.Height;
            double current = SliceGridTracks(sizes, item.Row, item.RowSpan).Sum() + gap * Math.Max(0, item.RowSpan - 1);
            double deficit = Math.Max(0D, required - current);
            if (deficit <= 0D) continue;
            List<int> flexible = Enumerable.Range(item.Row, item.RowSpan).Where(index => tracks[index].Kind != GridTrackKind.Fixed).ToList();
            if (flexible.Count == 0) continue;
            if (item.RowSpan > 1 && flexible.Any(index => tracks[index].Kind == GridTrackKind.Fraction)) {
                // Rows in fractions take the height of an item that spans them, in proportion.
                double[] spanned = SliceGridTracks(sizes, item.Row, item.RowSpan);
                DistributeGridFractions(SliceGridTracks(tracks, item.Row, item.RowSpan), spanned, required - gap * (item.RowSpan - 1));
                for (int index = 0; index < spanned.Length; index++) sizes[item.Row + index] = spanned[index];
                deficit = Math.Max(0D, required - spanned.Sum() - gap * (item.RowSpan - 1));
            }
            double addition = deficit / flexible.Count;
            foreach (int index in flexible) sizes[index] += addition;
        }

        if (declaredContentHeight.HasValue) {
            double trackSpace = Math.Max(0D, declaredContentHeight.Value - gap * Math.Max(0, tracks.Count - 1));
            if (tracks.Any(track => track.Kind == GridTrackKind.Fraction && track.Value > 0D)) DistributeGridFractions(tracks, sizes, trackSpace);
        }
        return sizes;
    }

    private void ApplyInitialGridItemWidth(GridItem item, HtmlRenderBoxStyle containerStyle, double cellWidth, int depth) {
        ResolveGridItemPercentages(item.Item, cellWidth);
        if (item.Item.Element != null) item.Item.Style = ResolveIntrinsicWidths(item.Item.Element,
            _styleResolver.ResolveIntrinsicWidthPercentages(item.Item.Element, item.Item.Style, cellWidth), cellWidth, depth);
        string alignment = ResolveGridItemAlignment(item, item.Item.Style.JustifySelf, containerStyle.JustifyItems);
        double targetWidth = alignment == "stretch" && !item.HasExplicitWidth && !HasHorizontalAutoMargin(item.Item.Style)
            ? cellWidth
            : ResolveColumnFlexCrossBasis(item.Item, cellWidth);
        ApplyGridItemWidth(item, targetWidth);
    }

    /// <summary>The percentages of a grid item refer to its cell, which is known only after the columns are sized.</summary>
    private void ResolveGridItemPercentages(FlexItem item, double cellWidth) {
        HtmlRenderBoxStyle style = item.Style;
        if (item.Element == null || item.ParentStyle == null || !style.ExplicitWidthUsesPercentage && !style.MaxWidthUsesPercentage
            && !style.MinWidthWithIndefiniteReference.HasValue) return;
        HtmlRenderBoxStyle inCell = _styleResolver.Resolve(item.Element, Math.Max(0D, cellWidth), item.ParentStyle);
        item.Style = style.Clone();
        if (style.ExplicitWidthUsesPercentage) item.Style.ExplicitWidth = inCell.ExplicitWidth;
        if (style.MaxWidthUsesPercentage) item.Style.MaxWidth = inCell.MaxWidth;
        if (style.MinWidthWithIndefiniteReference.HasValue) item.Style.MinWidth = inCell.MinWidth;
    }

    // Images keep their own size and ratio unless the author asks for stretching.
    private static string ResolveGridItemAlignment(GridItem item, string self, string container) =>
        (self == "auto" ? container : self) == "normal" && IsReplacedImageElementTag(item.Item.TagName)
            ? "start" : ResolveGridAlignment(self, container);

    private void ApplyFinalGridItemSize(GridItem item, HtmlRenderBoxStyle containerStyle, double cellWidth, double cellHeight, bool stretches) {
        HtmlRenderBoxStyle style = item.Item.Style.Clone();
        string horizontal = ResolveGridItemAlignment(item, style.JustifySelf, containerStyle.JustifyItems);
        string vertical = ResolveGridItemAlignment(item, style.AlignSelf, containerStyle.AlignItems);
        if (horizontal == "stretch" && !item.HasExplicitWidth && !HasHorizontalAutoMargin(style)) {
            double targetBoxWidth = Math.Max(0.01D, cellWidth - style.MarginLeft - style.MarginRight);
            style.ExplicitWidth = style.BorderBox ? targetBoxWidth : Math.Max(0.01D, targetBoxWidth - style.HorizontalInsets);
        }
        if (stretches && vertical == "stretch" && !item.HasExplicitHeight && !HasVerticalAutoMargin(style)) {
            double targetBoxHeight = Math.Max(0.01D, cellHeight - style.MarginTop - style.MarginBottom);
            style.AutoHeightLayoutStretch = true;
            double naturalBoxHeight = (item.Block!.UnfragmentedHeight ?? item.Block.Height)
                - style.MarginTop - style.MarginBottom;
            // An unchanged intrinsic column set retains auto height for page
            // planning. A different track allocation remains a real constraint.
            style.IntrinsicColumnHeightAllocation = HasMultiColumnLayout(style)
                && Math.Abs(targetBoxHeight - naturalBoxHeight) <= 0.0001D;
            style.ExplicitHeight = style.BorderBox ? targetBoxHeight : Math.Max(0.01D, targetBoxHeight - style.VerticalInsets);
        }
        item.Item.Style = style;
    }

    private static void ApplyGridItemWidth(GridItem item, double targetOuterWidth) {
        if (item.HasExplicitWidth) return;
        HtmlRenderBoxStyle style = item.Item.Style.Clone();
        double targetBoxWidth = Math.Max(0.01D, targetOuterWidth - style.MarginLeft - style.MarginRight);
        style.ExplicitWidth = style.BorderBox ? targetBoxWidth : Math.Max(0.01D, targetBoxWidth - style.HorizontalInsets);
        item.Item.Style = style;
    }

    private double ResolveGridHorizontalOffset(GridItem item, HtmlRenderBoxStyle containerStyle, double cellWidth) {
        HtmlRenderBoxStyle style = item.Item.Style;
        double outerWidth = ResolveColumnFlexOuterWidth(style, cellWidth);
        double remaining = Math.Max(0D, cellWidth - outerWidth);
        if (style.MarginLeftAuto || style.MarginRightAuto) {
            if (style.MarginLeftAuto && style.MarginRightAuto) return remaining / 2D;
            return style.MarginLeftAuto ? remaining : 0D;
        }
        double offset = ResolveGridAlignmentOffset(ResolveGridAlignment(style.JustifySelf, containerStyle.JustifyItems), remaining, item.Item.Source, "justify-self");
        return IsRightToLeft(containerStyle) ? cellWidth - outerWidth - offset : offset;
    }

    private double ResolveGridVerticalOffset(GridItem item, HtmlRenderBoxStyle containerStyle, double cellHeight) {
        HtmlRenderBoxStyle style = item.Item.Style;
        double remaining = Math.Max(0D, cellHeight - item.Block!.Height);
        if (style.MarginTopAuto || style.MarginBottomAuto) {
            if (style.MarginTopAuto && style.MarginBottomAuto) return remaining / 2D;
            return style.MarginTopAuto ? remaining : 0D;
        }
        return ResolveGridAlignmentOffset(ResolveGridAlignment(style.AlignSelf, containerStyle.AlignItems), remaining, item.Item.Source, "align-self");
    }

    private void ResolveGridVerticalOffsets(
        IReadOnlyList<GridItem> items,
        HtmlRenderBoxStyle containerStyle,
        GridAxisLayout rows) {
        foreach (GridItem item in items) {
            double cellHeight = rows.SpanSize(item.Row, item.RowSpan);
            item.OffsetY = ResolveGridVerticalOffset(item, containerStyle, cellHeight);
        }

        foreach (IGrouping<int, GridItem> rowGroup in items
            .Where(item => item.RowSpan == 1
                && !HasVerticalAutoMargin(item.Item.Style)
                && ResolveGridAlignment(item.Item.Style.AlignSelf, containerStyle.AlignItems) == "baseline")
            .GroupBy(item => item.Row)) {
            double sharedBaseline = rowGroup.Max(ResolveGridItemBaseline);
            foreach (GridItem item in rowGroup) {
                double remaining = Math.Max(0D, rows.SpanSize(item.Row, 1) - item.Block!.Height);
                item.OffsetY = Math.Min(remaining, Math.Max(0D, sharedBaseline - ResolveGridItemBaseline(item)));
            }
        }
    }

    private static double ResolveGridItemBaseline(GridItem item) {
        HtmlRenderText? firstText = EnumerateGridTextVisuals(item.Block!.Visuals)
            .Where(text => !text.IsPaintOnly && !text.IsOutOfFlowPaint)
            .OrderBy(text => text.LayoutY)
            .ThenBy(text => text.X)
            .FirstOrDefault();
        if (firstText == null) return item.Block.Height;
        // LayoutY is the line-box origin. Selected-face placement can move the
        // positioned one-em anchor within it; CSS relative paint must not move
        // the grid's alignment baseline with that visible displacement.
        return firstText.Y - firstText.RelativePaintOffsetY + firstText.Font.Size;
    }

    private static IEnumerable<HtmlRenderText> EnumerateGridTextVisuals(IEnumerable<HtmlRenderVisual> visuals) {
        foreach (HtmlRenderVisual visual in visuals) {
            if (visual is HtmlRenderText text) yield return text;
            IEnumerable<HtmlRenderVisual>? children = visual is HtmlRenderClipGroup clipGroup
                ? clipGroup.Visuals
                : visual is HtmlRenderPathClipGroup pathClipGroup
                    ? pathClipGroup.Visuals
                    : visual is HtmlRenderEffectGroup effectGroup
                        ? effectGroup.Visuals
                        : visual is HtmlRenderSemanticGroup semanticGroup
                            ? semanticGroup.Visuals
                            : visual is HtmlRenderLogicalTextGroup logicalTextGroup
                                ? logicalTextGroup.Visuals
                                : visual is HtmlRenderFormField formField ? formField.Visuals : null;
            if (children == null) continue;
            foreach (HtmlRenderText child in EnumerateGridTextVisuals(children)) yield return child;
        }
    }

    private double ResolveGridAlignmentOffset(string alignment, double remaining, string source, string property) {
        if (alignment == "end" || alignment == "flex-end") return remaining;
        if (alignment == "center") return remaining / 2D;
        if (alignment == "stretch" || alignment == "start" || alignment == "flex-start" || alignment == "baseline") return 0D;
        ReportUnsupportedGridValue(source, property + "=" + alignment);
        return 0D;
    }

    private static string ResolveGridAlignment(string self, string container) {
        string resolved = self == "auto" ? container : self;
        if (resolved == "normal") return "stretch";
        return resolved == "first baseline" ? "baseline" : resolved;
    }

    private static bool HasHorizontalAutoMargin(HtmlRenderBoxStyle style) => style.MarginLeftAuto || style.MarginRightAuto;
    private static bool HasVerticalAutoMargin(HtmlRenderBoxStyle style) => style.MarginTopAuto || style.MarginBottomAuto;

    private static bool IsSubgridTrackList(string value) {
        string normalized = value?.Trim() ?? string.Empty;
        if (!normalized.StartsWith("subgrid", StringComparison.OrdinalIgnoreCase)) return false;
        int cursor = "subgrid".Length;
        if (cursor < normalized.Length && !char.IsWhiteSpace(normalized[cursor]) && normalized[cursor] != '[') return false;
        while (cursor < normalized.Length) {
            while (cursor < normalized.Length && char.IsWhiteSpace(normalized[cursor])) cursor++;
            if (cursor >= normalized.Length) return true;
            if (normalized[cursor] != '[') return false;
            int close = normalized.IndexOf(']', cursor + 1);
            if (close < 0 || normalized.Substring(cursor + 1, close - cursor - 1).Trim().Length == 0) return false;
            cursor = close + 1;
        }
        return true;
    }
}
