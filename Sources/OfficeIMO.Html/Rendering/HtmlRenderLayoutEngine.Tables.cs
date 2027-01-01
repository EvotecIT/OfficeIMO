using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private HtmlRenderFlowBlock LayoutTable(
        IElement table,
        double containingWidth,
        HtmlRenderBoxStyle style,
        int depth,
        IElement? continuationTarget = null,
        TableFormattingStructure? formatting = null) {
        using OrdinaryPageSourceScope pageSourceScope = EnterTablePageSource();
        PrepareTableBoxStyleForSizing(style);
        double availableWidth = Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight);
        double tableWidth = ResolveBoxWidth(availableWidth, style);
        double contentWidth = Math.Max(1D, tableWidth - style.HorizontalInsets);
        formatting ??= BuildTableFormattingStructure(table, contentWidth, style, depth);
        string source = HtmlRenderStyleResolver.DescribeSource(table) + (formatting.Anonymous ? ":anonymous-table" : string.Empty);
        string structureKey = GetTableStructureElementKey(formatting.Anonymous ? formatting.Rows.FirstOrDefault()?.Element ?? table : table)
            + (formatting.Anonymous ? ":anonymous-table" : string.Empty);
        _tableFormattingKeys.Add(structureKey);
        HtmlRenderSemanticGroupRole tableRole = formatting.SemanticTable ? HtmlRenderSemanticGroupRole.Table : HtmlRenderSemanticGroupRole.Division;
        ReportUnsupportedTableValues(table, style);
        foreach ((IElement positionedCaption, HtmlRenderBoxStyle captionStyle) in formatting.PositionedCaptions) {
            HtmlRenderBoxStyle blockStyle = captionStyle.Clone();
            blockStyle.Display = "block";
            RegisterOutOfFlowElement(table, positionedCaption, blockStyle, style, depth + 1);
        }
        IReadOnlyList<TableFormattingRow> sourceRows = formatting.Rows;
        if (sourceRows.Count > _options.MaxTableRows) {
            throw HtmlDomLimit.Exceeded(
                HtmlRenderDiagnosticCodes.TableLimitExceeded,
                "HTML table row count exceeded the configured maximum.",
                nameof(HtmlRenderOptions.MaxTableRows), sourceRows.Count, _options.MaxTableRows);
        }
        IReadOnlyList<TableFormattingRow> headerRows = formatting.HeaderRows;
        IReadOnlyList<TableFormattingRow> footerRows = formatting.FooterRows;
        var headerRowSet = new HashSet<TableFormattingRow>(headerRows);
        var footerRowSet = new HashSet<TableFormattingRow>(footerRows);
        var bodyRows = formatting.BodyRows.ToList();

        // Continuation painting may omit earlier body rows, but their intrinsic
        // contributions still constrain the columns of the same source table.
        IReadOnlyList<TableFormattingRow> sizingRows = formatting.SizingRows;
        TableFormattingRow? continuationRow = continuationTarget == null ? null : sizingRows.FirstOrDefault(row => row.Contains(continuationTarget));
        int skippedBodyRows = 0;
        if (continuationRow != null) {
            int continuationIndex = bodyRows.FindIndex(row => ReferenceEquals(row, continuationRow));
            if (continuationIndex > 0) {
                // An authored table or row group height distributes surplus across
                // all of its rows. Preserve that sizing before removing earlier rows.
                if (style.ExplicitHeight.HasValue || style.MinHeight.HasValue
                    || HasAuthoredRowGroupHeight(continuationRow)) skippedBodyRows = continuationIndex;
                else bodyRows.RemoveRange(0, continuationIndex);
            }
        }
        var rows = new List<TableFormattingRow>(headerRows.Count + bodyRows.Count + footerRows.Count);
        rows.AddRange(headerRows);
        rows.AddRange(bodyRows);
        rows.AddRange(footerRows);
        int rowColumnCount = DetermineColumnCount(sizingRows);
        TableCaptionLayout? caption;
        double topCaptionHeight;
        double bottomCaptionHeight;
        double tableY;
        if (rowColumnCount == 0) {
            ResolveUsedTableHorizontalAutoMargins(table, style, containingWidth, tableWidth, formatting.Anonymous);
            caption = LayoutTableCaption(formatting.Caption, tableWidth, style, depth);
            if (continuationTarget != null && caption != null && caption.Side == "top") caption = null;
            topCaptionHeight = caption != null && caption.Side == "top" ? caption.Height : 0D;
            bottomCaptionHeight = caption != null && caption.Side == "bottom" ? caption.Height : 0D;
            tableY = style.MarginTop + topCaptionHeight;
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.EmptyTable, "A table contained no renderable rows or cells.", OfficeDiagnosticSeverity.Information, source);
            double emptyTableHeight = ResolveTableMinimumHeight(style);
            var emptyVisuals = new List<HtmlRenderVisual>();
            if (caption != null && caption.Side == "top") AppendTableCaption(emptyVisuals, caption, style.MarginLeft, style.MarginTop);
            AddBoxPaint(emptyVisuals, style, style.MarginLeft, tableY, tableWidth, emptyTableHeight, table);
            AddBoxOutlinePaint(emptyVisuals, style, style.MarginLeft, tableY, tableWidth, emptyTableHeight, table);
            if (caption != null && caption.Side == "bottom") AppendTableCaption(emptyVisuals, caption, style.MarginLeft, tableY + emptyTableHeight);
            double emptyHeight = style.MarginTop + topCaptionHeight + emptyTableHeight + bottomCaptionHeight + style.MarginBottom;
            IReadOnlyList<HtmlRenderVisual> semanticEmptyVisuals = new[] {
                new HtmlRenderSemanticGroup(
                    tableRole,
                    style.MarginLeft,
                    style.MarginTop,
                    tableWidth,
                    Math.Max(0.01D, topCaptionHeight + emptyTableHeight + bottomCaptionHeight),
                    emptyVisuals,
                    0,
                    source, logicalOrder: GetSemanticSourceOrder(table))
            };
            var emptyAssignments = new List<HtmlCssRunningStringAssignment>();
            if (!formatting.Anonymous) {
                // A table without rows can still hold a positioned caption.
                double emptyBoxHeight = topCaptionHeight + emptyTableHeight + bottomCaptionHeight;
                List<HtmlRenderVisual> below = new(), above = new();
                AppendTablePositionedVisuals(table, style, tableWidth, emptyBoxHeight, PositionedPaintBand.Negative, below, emptyAssignments);
                AppendTablePositionedVisuals(table, style, tableWidth, emptyBoxHeight, PositionedPaintBand.NonNegative, above, emptyAssignments);
                if (below.Count + above.Count > 0) semanticEmptyVisuals = below.Concat(semanticEmptyVisuals).Concat(above).ToArray();
            }
            return new HtmlRenderFlowBlock(style.Display == "inline-table" ? tableWidth + style.MarginLeft + style.MarginRight : containingWidth, emptyHeight, semanticEmptyVisuals, style.BreakBefore, style.BreakAfter, style.AvoidBreakInside, source, pageName: style.PageName, runningStringAssignments: emptyAssignments);
        }

        int columnCount = Math.Max(rowColumnCount, DetermineDeclaredColumnCount(table));
        CollapsedTableBorderLayout? sourceBorders = ResolveCollapsedTableBorderLayout(table, style, sizingRows,
            columnCount, contentWidth);
        if (sourceBorders != null) {
            style.TableCollapsedBorderInsets = sourceBorders.TableInsets;
            tableWidth = ResolveBoxWidth(availableWidth, style);
            contentWidth = Math.Max(1D, tableWidth - style.HorizontalInsets);
        }
        IReadOnlyList<TableFormattingRow> fragmentRows = skippedBodyRows > 0
            ? rows.Where((_, index) => index < headerRows.Count || index >= headerRows.Count + skippedBodyRows).ToArray()
            : rows;
        CollapsedTableBorderLayout? fragmentBorders = fragmentRows.SequenceEqual(sizingRows) ? sourceBorders
            : ResolveCollapsedTableBorderLayout(table, style, fragmentRows, columnCount, contentWidth);
        double horizontalSpacing = style.BorderCollapse == "collapse" ? 0D : style.BorderSpacingX;
        double verticalSpacing = style.BorderCollapse == "collapse" ? 0D : style.BorderSpacingY;
        double trackWidth = Math.Max(0.01D, contentWidth - horizontalSpacing * (columnCount + 1));
        double captionMinimumWidth = Math.Max(0D,
            MeasureTableCaptionMinimumWidth(formatting.Caption, contentWidth, style)
            - style.HorizontalInsets - horizontalSpacing * (columnCount + 1));
        IReadOnlyList<double> columnWidths = ResolveTableColumnWidths(sizingRows, table, columnCount, trackWidth, captionMinimumWidth, style, depth, sourceBorders, out double usedTrackWidth);
        if ((!style.ExplicitWidth.HasValue && style.TableLayout != "fixed") || usedTrackWidth > trackWidth + 0.0001D) {
            contentWidth = usedTrackWidth + horizontalSpacing * (columnCount + 1);
            tableWidth = contentWidth + style.HorizontalInsets;
        }
        ResolveUsedTableHorizontalAutoMargins(table, style, containingWidth, tableWidth, formatting.Anonymous);
        caption = LayoutTableCaption(formatting.Caption, tableWidth, style, depth);
        if (continuationTarget != null && caption != null && caption.Side == "top") caption = null;
        topCaptionHeight = caption != null && caption.Side == "top" ? caption.Height : 0D;
        bottomCaptionHeight = caption != null && caption.Side == "bottom" ? caption.Height : 0D;
        tableY = style.MarginTop + topCaptionHeight;
        double[] columnOffsets = CreateColumnOffsets(columnWidths);
        var rowLayouts = new List<TableRowLayout>();
        var occupiedColumns = new int[columnCount];
        var usedStyles = new UsedTableCellStyles();
        bool packsContent = _options.Mode == HtmlRenderMode.Paged && rows.Count >= _options.PackedTableRowThreshold;
        var cellFlows = new TableCellFlows();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            CheckCancellation();
            TableFormattingRow row = rows[rowIndex];
            IElement? rowGroupElement = row.GroupElement;
            HtmlRenderBoxStyle? rowGroupStyle = row.GroupStyle;
            HtmlRenderBoxStyle rowStyle = PrepareTablePercentageHeight(row.Style, style);
            if (_columnContentDepth > 0 && rowStyle.UnsupportedColumnBreaks.Length > 0)
                ReportUnsupportedMultiColumnValues(row.Element, rowStyle);
            var cellLayouts = new List<TableCellLayout>();
            int column = 0;
            double rowHeight = Math.Max(0D, rowStyle.ExplicitHeight ?? 0D);
            foreach (TableFormattingCell cell in row.Cells) {
                int requestedColumnSpan = cell.ColumnSpan;
                column = FindAvailableColumn(occupiedColumns, column, requestedColumnSpan);
                if (column >= columnCount) break;
                int columnSpan = Math.Max(1, Math.Min(requestedColumnSpan, columnCount - column));
                int rowSpan = ReadRowSpan(cell.RowSpan, rows, rowIndex);

                double cellOuterWidth = SumColumnWidths(columnWidths, column, columnSpan) + horizontalSpacing * (columnSpan - 1);
                HtmlRenderBoxStyle cellStyle = ReadFormattingCellStyle(cell, cellOuterWidth);
                if (_columnContentDepth > 0 && cellStyle.UnsupportedColumnBreaks.Length > 0)
                    ReportUnsupportedMultiColumnValues(cell.Element, cellStyle);
                // Repeated groups change fragment paint topology, not the source cell's
                // authored neighbors or the insets used to size its content.
                if (sourceBorders?.Cells.TryGetInsets(cell, out HtmlRenderBorderInsets sourceInsets) == true) {
                    cellStyle = usedStyles.Get(cellStyle, sourceInsets);
                } else if (fragmentBorders?.Cells.TryGetInsets(cell, out HtmlRenderBorderInsets collapsedInsets) == true) {
                    cellStyle = usedStyles.Get(cellStyle, collapsedInsets);
                } else cellStyle = usedStyles.Get(cellStyle, null);
                cellStyle = PrepareTablePercentageHeight(cellStyle, style);

                double cellContentWidth = Math.Max(1D, cellOuterWidth - cellStyle.HorizontalInsets);
                TableCellPercentageContent? percentageContent = PrepareTableCellPercentageContent(cell, cellContentWidth, cellStyle, style, depth + 1);
                HtmlRenderBoxStyle contentStyle = cellStyle;
                if (percentageContent?.Supported == true) {
                    // Percentage content does not feed its final cell-height
                    // basis back into the row's intrinsic minimum.
                    contentStyle = cellStyle.Clone();
                    contentStyle.ExplicitHeight = null;
                }
                HtmlInlineLayout inline = LayoutTableCellContent(cell, cellContentWidth, contentStyle, depth + 1);
                if (percentageContent != null) percentageContent.LogicalTextOrderCount = _nextLogicalTextOrder - percentageContent.LogicalTextOrderStart;
                double cellHeight = ResolveTableCellMinimumHeight(cellStyle, inline);
                if (rowSpan == 1) rowHeight = Math.Max(rowHeight, cellHeight);
                cellLayouts.Add(new TableCellLayout(cell.Element, cellStyle, inline, column, columnSpan, rowSpan, cellOuterWidth, cellHeight, cell.Nodes != null, cell.StructureKey, percentageContent));
                for (int occupiedColumn = column; occupiedColumn < column + columnSpan; occupiedColumn++) {
                    occupiedColumns[occupiedColumn] = Math.Max(occupiedColumns[occupiedColumn], rowSpan);
                }

                column += columnSpan;
                if (column >= columnCount) break;
            }

            var rowLayout = new TableRowLayout(
                row.Element,
                rowStyle,
                rowGroupElement,
                rowGroupStyle,
                cellLayouts,
                rowHeight,
                headerRowSet.Contains(row),
                footerRowSet.Contains(row), row.Anonymous, row.ContinuationElement, row.StructureKey);
            if (packsContent && !rowLayout.IsHeader && !rowLayout.IsFooter) rowLayout.PackContent(_packedTableRows ??= new HtmlRenderPackedVisuals.Writer(), cellFlows);
            rowLayouts.Add(rowLayout);
            DecrementOccupancy(occupiedColumns);
        }

        ResolveTableBaselines(rowLayouts);
        ResolveSpanningRowHeights(rowLayouts, verticalSpacing);
        ApplyTableHeights(rowLayouts, style, verticalSpacing);
        ResolveTableCellPercentageContent(rowLayouts, verticalSpacing, depth + 1);
        double freshRowCapacity = Math.Max(0D, _activePageGeometry.ContentHeight - style.VerticalInsets
            - rowLayouts.Where(row => row.IsHeader || row.IsFooter).Sum(row => row.Height + verticalSpacing));
        ResolveTableCellContentOffsets(rowLayouts, verticalSpacing, _options.Mode == HtmlRenderMode.Paged ? freshRowCapacity : double.PositiveInfinity);
        ApplyTableCellContentOverflow(rowLayouts, verticalSpacing);
        if (skippedBodyRows > 0) rowLayouts.RemoveRange(headerRows.Count, skippedBodyRows);

        double rowsHeight = verticalSpacing * (rowLayouts.Count + 1);
        for (int rowIndex = 0; rowIndex < rowLayouts.Count; rowIndex++) rowsHeight += rowLayouts[rowIndex].Height;
        double tableHeight = style.VerticalInsets + rowsHeight;
        var visuals = new List<HtmlRenderVisual>();
        var breakOffsets = new List<double>();
        var continuationVisuals = new List<HtmlRenderVisual>();
        var trailingVisuals = new List<HtmlRenderVisual>();
        var runningStringAssignments = new List<HtmlCssRunningStringAssignment>();
        var continuationBreakProgress = new List<HtmlInlineBreakProgress>();
        var forcedBreaks = new List<HtmlRenderForcedBreak>();
        var lineBreakGroups = new List<HtmlRenderLineBreakGroup>();
        double continuationHeight = 0D;
        double trailingStart = 0D;
        double trailingHeight = 0D;
        var navigationDestinations = new List<HtmlRenderVisual>();
        // Positioned boxes stand beside the table in the document structure, which allows only rows and captions inside it.
        var boxesBelow = new List<HtmlRenderVisual>();
        var boxesAbove = new List<HtmlRenderVisual>();
        // The boxes of repeated headers and footers, below and above the paint of their rows.
        List<HtmlRenderVisual> continuationBelow = new(), continuationAbove = new(), trailingBelow = new(), trailingAbove = new();
        bool collectingLeadingHeaders = true;
        if (_options.Mode == HtmlRenderMode.Paged) LeaveOutTransformsOfTallTableBoxes(rowLayouts, verticalSpacing, freshRowCapacity);
        IReadOnlyList<(int Start, int End)> tallKeeps = _options.Mode == HtmlRenderMode.Paged
            ? DivideKeepsOfTallTableBoxes(rowLayouts, verticalSpacing, freshRowCapacity) : Array.Empty<(int Start, int End)>();
        IReadOnlyList<bool> canBreakAfterRows = ResolveRowBreakAvailability(rowLayouts, verticalSpacing,
            tableY + style.BorderTopWidth + style.PaddingTop + verticalSpacing,
            freshRowCapacity,
            out IReadOnlyList<bool> hasSpanningCellsAfterRows,
            out IReadOnlyList<HtmlRenderBreakRange> safeBreakRanges);
        IReadOnlyList<HtmlRenderAvoidBreakRange> tallKeepRanges = ResolveTallTableKeepRanges(tallKeeps, rowLayouts, verticalSpacing,
            tableY + style.BorderTopWidth + style.PaddingTop + verticalSpacing, canBreakAfterRows, hasSpanningCellsAfterRows);
        foreach (HtmlRenderBreakRange range in safeBreakRanges) {
            breakOffsets.Add(range.Start);
            breakOffsets.Add(range.End);
        }
        if (caption != null && caption.Side == "top") AppendTableCaption(visuals, caption, style.MarginLeft, style.MarginTop);
        bool paintSeparateBorders = style.BorderCollapse != "collapse";
        int tablePaintStart = visuals.Count;
        AddBoxPaint(visuals, style, style.MarginLeft, tableY, tableWidth, tableHeight, table, paintSeparateBorders);
        HtmlRenderShape? tableBackdrop = visuals.Skip(tablePaintStart).OfType<HtmlRenderShape>()
            .FirstOrDefault(visual => visual.CanExtendFragmentBackground);
        int rowBackgroundStart = visuals.Count;
        bool packsRows = _options.Mode == HtmlRenderMode.Paged && rowLayouts.Count >= _options.PackedTableRowThreshold;
        var rowBackgroundLayers = new List<TableRowBackgroundLayer>();
        var reusableHeaders = new List<TableRowBackgroundLayer>();
        List<HtmlRenderVisual>? fadedGroupBackground = null;
        HtmlRenderRectangle rowGroupBox = default;
        double contentX = style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft;
        double rowY = tableY + style.BorderTopWidth + style.PaddingTop + verticalSpacing;
        double contentPaintExtent = rowY;
        double headerStart = rowY;
        var hasBodyAfter = new bool[rowLayouts.Count];
        bool bodySeen = false;
        for (int rowIndex = rowLayouts.Count - 1; rowIndex >= 0; rowIndex--) {
            hasBodyAfter[rowIndex] = bodySeen;
            TableRowLayout candidate = rowLayouts[rowIndex];
            if (!candidate.IsHeader && !candidate.IsFooter) bodySeen = true;
        }

        for (int rowIndex = 0; rowIndex < rowLayouts.Count; rowIndex++) {
            CheckCancellation();
            TableRowLayout row = rowLayouts[rowIndex];
            int rowVisualStart = visuals.Count, rowBelowStart = boxesBelow.Count, rowAboveStart = boxesAbove.Count;
            if (row.IsFooter && trailingVisuals.Count == 0) trailingStart = rowY;
            var rowVisuals = new List<HtmlRenderVisual>();
            double rowPaintX = contentX + horizontalSpacing;
            double rowPaintWidth = Math.Max(0.01D, contentWidth - horizontalSpacing * 2D);
            bool paintsAsGroup = PaintsAsTableGroup(row.GroupStyle);
            // A translucent, masked, blended or filtered row or group is painted as a whole, so its background is painted with its cells instead of below them.
            List<HtmlRenderVisual>? fadedRowBackground = null;
            void PaintRowBackground(HtmlRenderBoxStyle paintStyle, int count, double height, IElement element, bool group) {
                string description = HtmlRenderStyleResolver.DescribeSource(element);
                TableRowBackgroundLayer Paint(CollapsedTableBorderLayout? layout) {
                    var target = new List<HtmlRenderVisual>();
                    var half = layout == null ? default : ResolveCollapsedTablePerimeterInsets(
                        layout.Winners, rowIndex, rowIndex + count, columnCount, style.Direction == "rtl");
                    var borders = new HtmlRenderBorderInsets(2D * half.Top, 2D * half.Right, 2D * half.Bottom, 2D * half.Left);
                    OfficeClipPath? clip = null;
                    if (layout != null && half.Horizontal + half.Vertical > 0D && (paintStyle.BackgroundColorClip == "border-area"
                        || paintStyle.BackgroundImageLayers.Any(layer => layer.Clip == "border-area"))) {
                        clip = CollapsedRowBorderArea(layout, rowLayouts, rowIndex, count, columnWidths,
                            rowPaintWidth, height, half, style.Direction == "rtl");
                    }
                    AddBoxBackground(target, paintStyle, rowPaintX - half.Left, rowY - half.Top,
                        rowPaintWidth + half.Horizontal, height + half.Vertical, borders, element, description, description, clip);
                    return new TableRowBackgroundLayer(target, group, row.IsFooter);
                }

                TableRowBackgroundLayer current = Paint(fragmentBorders);
                if (paintsAsGroup || !group && PaintsAsTableGroup(row.Style)) {
                    if (group) fadedGroupBackground = current.Visuals.ToList();
                    else fadedRowBackground = current.Visuals.ToList();
                    return;
                }
                if (current.Visuals.Count > 0) rowBackgroundLayers.Add(current);
                // A resumed body can win the header edge for this fragment only.
                if (row.IsHeader) {
                    var repeated = ReferenceEquals(sourceBorders, fragmentBorders) ? current : Paint(sourceBorders);
                    if (repeated.Visuals.Count > 0) reusableHeaders.Add(repeated);
                }
            }

            bool startsRowGroup = row.GroupElement != null
                && (rowIndex == 0 || !ReferenceEquals(rowLayouts[rowIndex - 1].GroupElement, row.GroupElement));
            if (startsRowGroup || row.GroupElement == null) fadedGroupBackground = null;
            if (startsRowGroup && row.GroupStyle != null) {
                int groupRowCount = 0;
                double groupHeight = 0D;
                for (int groupRowIndex = rowIndex;
                     groupRowIndex < rowLayouts.Count && ReferenceEquals(rowLayouts[groupRowIndex].GroupElement, row.GroupElement);
                     groupRowIndex++) {
                    groupRowCount++;
                    groupHeight += rowLayouts[groupRowIndex].Height;
                }
                groupHeight += verticalSpacing * Math.Max(0, groupRowCount - 1);
                rowGroupBox = new HtmlRenderRectangle(rowPaintX, rowY, rowPaintWidth, Math.Max(0.01D, groupHeight));
                PaintRowBackground(row.GroupStyle, groupRowCount, groupHeight, row.GroupElement!, true);
                AddElementNamedDestination(navigationDestinations, row.GroupElement!, rowPaintX, rowY, navigationDestinations.Count);
            }
            PaintRowBackground(row.Style, 1, row.Height, row.Element, false);
            if (!row.Anonymous) AddElementNamedDestination(navigationDestinations, row.Element, rowPaintX, rowY, navigationDestinations.Count);
            var rowBox = new HtmlRenderRectangle(rowPaintX, rowY, rowPaintWidth, Math.Max(0.01D, row.Height));
            row.ReadyVisuals();
            foreach (TableCellLayout cell in row.Cells) {
                double logicalCellX = horizontalSpacing + columnOffsets[cell.Column] + horizontalSpacing * cell.Column;
                double cellX = contentX + (style.Direction == "rtl" ? contentWidth - logicalCellX - cell.Width : logicalCellX);
                double cellHeight = GetSpanningHeight(rowLayouts, rowIndex, cell.RowSpan, verticalSpacing);
                if (continuationTarget == null) RecordTableCellPlacement(table, style, row, rowBox, rowGroupBox, cell, cellX);
                var cellVisuals = new List<HtmlRenderVisual>();
                HtmlRenderBoxStyle boxStyle = cell.Style;
                if (boxStyle.HidesEmptyCells && style.BorderCollapse != "collapse" && !cell.Anonymous && IsEmptyTableCell(cell)) {
                    boxStyle = boxStyle.Clone();
                    boxStyle.PaintVisible = false;
                }
                AddBoxPaint(cellVisuals, boxStyle, cellX, rowY, cell.Width, cellHeight, cell.Element, paintSeparateBorders);
                if (!cell.Anonymous) AddElementNamedDestination(navigationDestinations, cell.Element, cellX, rowY, navigationDestinations.Count);
                double textX = cellX + cell.Style.BorderLeftWidth + cell.Style.PaddingLeft;
                double textY = rowY + cell.ContentOffsetY;
                contentPaintExtent = Math.Max(contentPaintExtent, textY + cell.Inline.PagedPaintExtent);
                if (!row.IsHeader && !row.IsFooter
                    && (cell.RowSpan > 1 || HasTableContentCutsInRow(safeBreakRanges, rowY, row.Height)
                        || cell.Inline.PagedPaintExtent > cell.Inline.Height + 0.0001D))
                    AppendTableCellLineBreakGroups(lineBreakGroups, cell, textY);
                AppendCellPositionedVisuals(cell, cellX, rowY, cellHeight, PositionedPaintBand.Negative, cellVisuals, runningStringAssignments);
                foreach (HtmlRenderVisual visual in cell.Visuals) {
                    cellVisuals.Add(visual.Translate(textX, textY, cellVisuals.Count));
                }
                if (!cell.Anonymous) runningStringAssignments.AddRange(ResolveRunningStringAssignments(
                    cell.Element, cell.Style, textY));
                foreach (HtmlCssRunningStringAssignment assignment in cell.Inline.RunningStringAssignments) {
                    runningStringAssignments.Add(assignment.Translate(textY));
                }
                AppendCellPositionedVisuals(cell, cellX, rowY, cellHeight, PositionedPaintBand.NonNegative, cellVisuals, runningStringAssignments);
                AddBoxOutlinePaint(cellVisuals, cell.Style, cellX, rowY, cell.Width, cellHeight, cell.Element);
                string cellSource = HtmlRenderStyleResolver.DescribeSource(cell.Element);
                var cellBox = new HtmlRenderRectangle(cellX, rowY, Math.Max(0.01D, cell.Width), Math.Max(0.01D, cellHeight));
                cellVisuals = ApplyTableGroupEffects(cellVisuals, cell.Style, cellBox, cellX, rowY, cell.Width, cellHeight, cellSource);
                InsertFadedTableBackground(cellVisuals, fadedRowBackground, cellX, rowY, cell.Width, cellHeight);
                cellVisuals = ApplyTableGroupEffects(cellVisuals, row.Style, rowBox, cellX, rowY, cell.Width, cellHeight, cellSource);
                InsertFadedTableBackground(cellVisuals, fadedGroupBackground, cellX, rowY, cell.Width, cellHeight);
                cellVisuals = ApplyTableGroupEffects(cellVisuals, row.GroupStyle, rowGroupBox, cellX, rowY, cell.Width, cellHeight, cellSource);
                bool headerCell = formatting.SemanticTable && !cell.Anonymous && HasHeaderCellSemantics(cell.Element);
                HtmlRenderSemanticGroupRole cellRole = formatting.SemanticTable && (cell.Anonymous || HasCellSemantics(cell.Element))
                    ? headerCell ? HtmlRenderSemanticGroupRole.TableHeaderCell : HtmlRenderSemanticGroupRole.TableCell
                    : !cell.Anonymous && TryResolveSemanticGroupRole(cell.Element.TagName, out HtmlRenderSemanticGroupRole authoredRole) ? authoredRole : HtmlRenderSemanticGroupRole.Division;
                // Spans belong to cells. A cell of a table without table semantics, such as one displayed as a block, is a plain group.
                bool spansCells = cellRole is HtmlRenderSemanticGroupRole.TableCell or HtmlRenderSemanticGroupRole.TableHeaderCell;
                rowVisuals.Add(new HtmlRenderSemanticGroup(
                    cellRole,
                    cellX,
                    rowY,
                    cell.Width,
                    Math.Max(0.01D, cellHeight),
                    cellVisuals,
                    rowVisuals.Count,
                    HtmlRenderStyleResolver.DescribeSource(cell.Element),
                    spansCells ? cell.Span : 1,
                    spansCells ? cell.RowSpan : 1,
                    headerCell ? ResolveTableHeaderScope(cell.Element) : null,
                    structureElementKey: cell.StructureKey ?? GetTableStructureElementKey(cell.Element)));
            }

            // An automatic position needs the places of the cells, so the boxes of a row group follow its last row.
            AppendRowPositionedVisuals(PositionedPaintBand.Negative, boxesBelow);
            AppendRowPositionedVisuals(PositionedPaintBand.NonNegative, boxesAbove);
            void AppendRowPositionedVisuals(PositionedPaintBand band, List<HtmlRenderVisual> target) {
                if (row.GroupStyle != null && (rowIndex + 1 == rowLayouts.Count || !ReferenceEquals(rowLayouts[rowIndex + 1].GroupElement, row.GroupElement)))
                    AppendTablePartPositionedVisuals(row.GroupElement!, rowGroupBox, row.GroupStyle, null, default, band, target, runningStringAssignments);
                if (!row.Anonymous)
                    AppendTablePartPositionedVisuals(row.Element, rowBox, row.Style, row.GroupStyle, rowGroupBox, band, target, runningStringAssignments);
            }

            bool semanticRow = formatting.SemanticTable && (row.Anonymous || HasRowSemantics(row.Element));
            var rowGroup = new HtmlRenderSemanticGroup(
                semanticRow ? HtmlRenderSemanticGroupRole.TableRow : HtmlRenderSemanticGroupRole.Division,
                contentX,
                rowY,
                contentWidth,
                Math.Max(0.01D, row.Height),
                rowVisuals,
                visuals.Count,
                HtmlRenderStyleResolver.DescribeSource(row.Element),
                structureElementKey: row.StructureKey ?? GetTableStructureElementKey(row.Element),
                tableRowGroup: semanticRow && row.GroupElement != null ? new HtmlRenderTableRowGroup(
                    row.IsHeader ? HtmlRenderTableRowGroupKind.Head : row.IsFooter ? HtmlRenderTableRowGroupKind.Foot : HtmlRenderTableRowGroupKind.Body,
                    GetTableStructureElementKey(row.GroupElement), GetSemanticSourceOrder(row.GroupElement)) : null);
            // Headers and footers are few and are copied to every page.
            visuals.Add(packsRows && !row.IsHeader && !row.IsFooter
                ? rowGroup.Pack(_packedTableRows ??= new HtmlRenderPackedVisuals.Writer()) : rowGroup);

            bool rowIndependent = !row.IsHeader
                && !row.IsFooter
                && !hasSpanningCellsAfterRows[rowIndex]
                && (rowIndex == 0 || !hasSpanningCellsAfterRows[rowIndex - 1])
                && canBreakAfterRows[rowIndex]
                && (rowIndex == 0 || canBreakAfterRows[rowIndex - 1]);
            // A short row moves to the next page whole; only a tall row is cut between its lines.
            if (rowIndependent
                && !row.Style.AvoidBreakInside
                && row.GroupStyle?.AvoidBreakInside != true
                && !HasTransformedPaint(row)
                && IsTallTableRow(row, freshRowCapacity)) {
                AddTableRowInternalBreakOffsets(breakOffsets, row, rowY);
            }

            if (collectingLeadingHeaders && row.IsHeader) {
                for (int visualIndex = rowVisualStart; visualIndex < visuals.Count; visualIndex++) {
                    continuationVisuals.Add(visuals[visualIndex].Translate(0D, -headerStart, continuationVisuals.Count));
                }

                RepeatRowBoxes(boxesBelow, rowBelowStart, headerStart, continuationBelow);
                RepeatRowBoxes(boxesAbove, rowAboveStart, headerStart, continuationAbove);
                continuationHeight += row.Height + verticalSpacing;
            } else {
                collectingLeadingHeaders = false;
            }

            if (row.IsFooter) {
                for (int visualIndex = rowVisualStart; visualIndex < visuals.Count; visualIndex++) {
                    trailingVisuals.Add(visuals[visualIndex].Translate(0D, -trailingStart, trailingVisuals.Count));
                }

                RepeatRowBoxes(boxesBelow, rowBelowStart, trailingStart, trailingBelow);
                RepeatRowBoxes(boxesAbove, rowAboveStart, trailingStart, trailingAbove);
                trailingHeight += row.Height + verticalSpacing;
            }

            // Everything the rest of the table needs from this row is in its visuals and heights now.
            row.ReleaseContent();
            rowY += row.Height + verticalSpacing;
            HtmlPageBreakTarget forcedTarget = ApplicableForcedFlowBreak(row.Style.BreakAfter);
            if (forcedTarget == HtmlPageBreakTarget.None && rowIndex + 1 < rowLayouts.Count) {
                forcedTarget = ApplicableForcedFlowBreak(rowLayouts[rowIndex + 1].Style.BreakBefore);
            }
            if (forcedTarget != HtmlPageBreakTarget.None && canBreakAfterRows[rowIndex]) {
                forcedBreaks.Add(new HtmlRenderForcedBreak(rowY, forcedTarget));
            }
            bool headerHasBodyAfter = row.IsHeader && hasBodyAfter[rowIndex];
            if (!headerHasBodyAfter && canBreakAfterRows[rowIndex]) {
                breakOffsets.Add(rowY);
                TableRowLayout? nextBodyRow = null;
                for (int nextRowIndex = rowIndex + 1; nextRowIndex < rowLayouts.Count; nextRowIndex++) {
                    TableRowLayout candidate = rowLayouts[nextRowIndex];
                    if (candidate.IsHeader || candidate.IsFooter) continue;
                    nextBodyRow = candidate;
                    break;
                }
                if (!hasSpanningCellsAfterRows[rowIndex] && nextBodyRow?.ContinuationElement != null) {
                    continuationBreakProgress.Add(new HtmlInlineBreakProgress(rowY, 0, nextBodyRow.ContinuationElement));
                }
            }
        }
        InsertTableRowBackgroundLayers(visuals, rowBackgroundLayers, rowBackgroundStart, 0D);
        InsertTableRowBackgroundLayers(continuationVisuals, reusableHeaders, 0, -headerStart);
        InsertTableRowBackgroundLayers(trailingVisuals,
            rowBackgroundLayers.Where(layer => layer.IsFooter), 0, -trailingStart);
        if (style.BorderCollapse == "collapse") {
            int borderVisualStart = visuals.Count;
            HtmlRenderBorderLines.Grid? grid = packsRows && IsInPlainFlow(table) ? new HtmlRenderBorderLines.Grid(DescribeCollapsedBorders(table)) : null;
            AddCollapsedTableBorders(visuals, table, style, fragmentBorders, rowLayouts, columnWidths, columnOffsets, contentX, tableY + style.BorderTopWidth + style.PaddingTop, grid);
            HtmlRenderBorderLines? borderLines = grid?.ToVisual(visuals.Count);
            if (borderLines != null) visuals.Add(borderLines);
            IEnumerable<HtmlRenderVisual> collapsedBorders = borderLines != null ? borderLines.Lines : visuals.Skip(borderVisualStart).ToArray();
            if (continuationVisuals.Count > 0) {
                IEnumerable<HtmlRenderVisual> headerBorders = collapsedBorders;
                if (!ReferenceEquals(sourceBorders, fragmentBorders) && sourceBorders != null) {
                    // A resumed body's winning edge belongs only to that fragment.
                    // Future headers retain the original source header's grid rules.
                    var sourceHeaderBorders = new List<HtmlRenderVisual>();
                    AddCollapsedTableBorders(sourceHeaderBorders, table, style, sourceBorders,
                        rowLayouts.TakeWhile(row => row.IsHeader).ToArray(), columnWidths, columnOffsets,
                        contentX, tableY + style.BorderTopWidth + style.PaddingTop);
                    headerBorders = sourceHeaderBorders;
                }
                AppendRepeatedCollapsedBorders(continuationVisuals, headerBorders,
                    headerStart, headerStart + continuationHeight);
            }
            if (trailingVisuals.Count > 0) {
                AppendRepeatedCollapsedBorders(trailingVisuals, collapsedBorders,
                    trailingStart, trailingStart + trailingHeight);
            }
            // A repeated header and the resumed body each retain their source edge.
            // Add the body edge after capturing the reusable header, so it is not
            // incorrectly copied into the next repeated header's paint.
            if (!ReferenceEquals(sourceBorders, fragmentBorders) && sourceBorders != null
                && continuationRow?.Cells.FirstOrDefault() is TableFormattingCell resumedCell
                && sourceBorders.Cells.TryGetPlacement(resumedCell, out CollapsedTableCellPlacement placement)
                && rowLayouts.TakeWhile(row => row.IsHeader).Any()) {
                double boundaryY = tableY + style.BorderTopWidth + style.PaddingTop
                    + rowLayouts.TakeWhile(row => row.IsHeader).Sum(row => row.Height);
                AddCollapsedTableHorizontalBoundary(visuals, sourceBorders, placement.RowIndex,
                    columnWidths, columnOffsets, contentX, boundaryY, style.Direction == "rtl", source);
            }
        }
        _hasRepeatedTableGroups |= _options.Mode == HtmlRenderMode.Paged && continuationVisuals.Count + trailingVisuals.Count > 0;
        double continuationSourceEnd = headerStart + continuationHeight;
        if (style.BorderCollapse == "collapse") {
            // Repeated row groups start at grid centerlines. Reserve the outside
            // halves too, so their paint and following content stay in the page.
            if (continuationVisuals.Count > 0) {
                for (int index = 0; index < continuationVisuals.Count; index++) {
                    continuationVisuals[index] = continuationVisuals[index].Translate(0D, style.BorderTopWidth, index);
                }
                foreach (List<HtmlRenderVisual> boxes in new[] { continuationBelow, continuationAbove }) {
                    for (int index = 0; index < boxes.Count; index++) boxes[index] = boxes[index].Translate(0D, style.BorderTopWidth, index);
                }
                continuationHeight += style.BorderTopWidth;
            }
            if (trailingVisuals.Count > 0) trailingHeight += style.BorderBottomWidth;
        }
        AddBoxOutlinePaint(visuals, style, style.MarginLeft, tableY, tableWidth, tableHeight, table);
        if (caption != null && caption.Side == "bottom") AppendTableCaption(visuals, caption, style.MarginLeft, tableY + tableHeight);

        double heightWithCaptions = topCaptionHeight + tableHeight + bottomCaptionHeight;
        if (!formatting.Anonymous) {
            var tableBoxes = new List<HtmlRenderVisual>();
            AppendTablePositionedVisuals(table, style, tableWidth, heightWithCaptions, PositionedPaintBand.Negative, tableBoxes, runningStringAssignments);
            boxesBelow.InsertRange(0, tableBoxes);
            AppendTablePositionedVisuals(table, style, tableWidth, heightWithCaptions, PositionedPaintBand.NonNegative, boxesAbove, runningStringAssignments);
        }
        double outerHeight = style.MarginTop + topCaptionHeight + tableHeight + bottomCaptionHeight + style.MarginBottom;
        breakOffsets.Add(outerHeight);
        if (boxesBelow.Count > 0 && EstablishesTableStackingContext(style)) {
            // The boxes below a table with its own stacking context are still above its background.
            int backgroundCount = rowBackgroundStart - tablePaintStart;
            boxesBelow.InsertRange(0, visuals.GetRange(tablePaintStart, backgroundCount));
            visuals.RemoveRange(tablePaintStart, backgroundCount);
        }
        var semanticVisuals = new List<HtmlRenderVisual>(boxesBelow) {
            new HtmlRenderSemanticGroup(
                tableRole,
                style.MarginLeft,
                style.MarginTop,
                tableWidth,
                Math.Max(0.01D, topCaptionHeight + tableHeight + bottomCaptionHeight),
                visuals,
                0,
                source,
                structureElementKey: structureKey, logicalOrder: GetSemanticSourceOrder(table))
        };
        semanticVisuals.AddRange(boxesAbove);
        semanticVisuals.AddRange(navigationDestinations);
        PrependRepeatedTableBackdrop(continuationVisuals, tableBackdrop, continuationHeight);
        IReadOnlyList<HtmlRenderVisual> semanticContinuationVisuals = continuationVisuals.Count == 0
            ? Array.Empty<HtmlRenderVisual>()
            : continuationBelow.Append(
                new HtmlRenderSemanticGroup(
                    tableRole,
                    style.MarginLeft,
                    0D,
                    tableWidth,
                    Math.Max(0.01D, continuationHeight),
                    continuationVisuals,
                    0,
                    source,
                    structureElementKey: structureKey, logicalOrder: GetSemanticSourceOrder(table))).Concat(continuationAbove).ToArray();
        IReadOnlyList<HtmlRenderVisual> semanticTrailingVisuals = trailingVisuals.Count == 0
            ? Array.Empty<HtmlRenderVisual>()
            : trailingBelow.Append(
                new HtmlRenderSemanticGroup(
                    tableRole,
                    style.MarginLeft,
                    0D,
                    tableWidth,
                    Math.Max(0.01D, trailingHeight),
                    trailingVisuals,
                    0,
                    source,
                    structureElementKey: structureKey, logicalOrder: GetSemanticSourceOrder(table))).Concat(trailingAbove).ToArray();
        double trailingSourceEnd = caption != null && caption.Side == "bottom"
            ? tableY + tableHeight
            : outerHeight;
        IEnumerable<HtmlRenderTrailingGroup> trailingGroups = trailingVisuals.Count > 0 && trailingHeight > 0D
            ? new[] { new HtmlRenderTrailingGroup(0D, trailingStart, trailingSourceEnd, trailingHeight, semanticTrailingVisuals) }
            : Array.Empty<HtmlRenderTrailingGroup>();
        HtmlPageBreakTarget effectiveBreakBefore = ApplicableForcedFlowBreak(style.BreakBefore);
        if (effectiveBreakBefore == HtmlPageBreakTarget.None && rowLayouts.Count > 0) {
            effectiveBreakBefore = ApplicableForcedFlowBreak(rowLayouts[0].Style.BreakBefore);
        }
        // A box below the end of the table continues in the columns around it.
        double positionedEnd = _columnContentDepth > 0 && _localPositionedElements.Count > 0 && !style.AvoidBreakInside ? ResolveColumnStaticPositionPaintExtent(semanticVisuals) : 0D;
        bool continues = positionedEnd > outerHeight + 0.0001D;
        double paintExtent = Math.Max(outerHeight, contentPaintExtent);
        if (continues) safeBreakRanges = safeBreakRanges.Append(new HtmlRenderBreakRange(outerHeight, positionedEnd)).ToArray();
        var block = new HtmlRenderFlowBlock(
            style.Display == "inline-table" ? tableWidth + style.MarginLeft + style.MarginRight : containingWidth,
            outerHeight,
            semanticVisuals,
            effectiveBreakBefore,
            style.BreakAfter,
            style.AvoidBreakInside,
            source,
            breakOffsets,
            lineBreakGroups: lineBreakGroups,
            trailingGroups: trailingGroups,
            continuationVisuals: semanticContinuationVisuals,
            continuationHeight: continuationHeight,
            continuationStartsAfter: continuationSourceEnd,
            pageName: style.PageName,
            runningStringAssignments: runningStringAssignments,
            inlineBreakProgress: continuationBreakProgress,
            supportsInlineContinuationReflow: continuationBreakProgress.Count > 0,
            forcedBreaks: forcedBreaks,
            pagedPaintExtent: Math.Max(paintExtent, positionedEnd),
            avoidBreakRanges: tallKeepRanges,
            safeBreakRanges: safeBreakRanges);
        if (!continues) return block;
        HtmlRenderFlowBlock overflow = block.ForPagination();
        block = block.WithVisuals(block.Visuals, pagedPaintExtent: paintExtent);
        block.ColumnOverflowContent = overflow;
        return block;
    }

    /// <summary>Applies table border fallback and removes provisional auto-margin placement before measuring columns.</summary>
    private static void PrepareTableBoxStyleForSizing(HtmlRenderBoxStyle style) {
        style.TableCollapsedBorderInsets = null;
        if (style.BorderCollapse == "collapse") {
            style.PaddingTop = style.PaddingRight = style.PaddingBottom = style.PaddingLeft = 0D;
        }
        // Replace only previously resolved auto-margin space. The remaining
        // margins still carry authored values and float-avoidance offsets.
        RemoveHorizontalAutoMarginShares(style);
    }

    /// <summary>Whether a cell shows nothing, generated content included, and holds nothing but collapsible space.</summary>
    private static bool IsEmptyTableCell(TableCellLayout cell) => cell.Visuals.Count == 0 && cell.Element.ChildNodes.All(node => node.NodeType == NodeType.Comment
        || cell.Style.WhiteSpaceCollapse == "collapse" && node.NodeType == NodeType.Text && node.TextContent.Trim(' ', '\t', '\r', '\n', '\f').Length == 0);

    private int DetermineColumnCount(IReadOnlyList<TableFormattingRow> rows) {
        var occupancy = new List<int>();
        int maximum = 0;
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            int column = 0;
            foreach (TableFormattingCell cell in rows[rowIndex].Cells) {
                int columnSpan = cell.ColumnSpan;
                column = FindAvailableColumn(occupancy, column, columnSpan);
                long columnEnd = (long)column + columnSpan;
                EnsureTableColumnLimit(columnEnd);
                EnsureOccupancySize(occupancy, (int)columnEnd);
                int rowSpan = ReadRowSpan(cell.RowSpan, rows, rowIndex);
                for (int occupiedColumn = column; occupiedColumn < column + columnSpan; occupiedColumn++) {
                    occupancy[occupiedColumn] = Math.Max(occupancy[occupiedColumn], rowSpan);
                }

                column += columnSpan;
                maximum = Math.Max(maximum, column);
            }

            DecrementOccupancy(occupancy);
        }

        return maximum;
    }

    private void EnsureTableColumnLimit(long count) {
        if (count <= _options.MaxTableColumns) return;
        throw HtmlDomLimit.Exceeded(
            HtmlRenderDiagnosticCodes.TableLimitExceeded,
            "HTML table column count exceeded the configured maximum.",
            nameof(HtmlRenderOptions.MaxTableColumns),
            count,
            _options.MaxTableColumns);
    }

    private static int FindAvailableColumn(IReadOnlyList<int> occupancy, int start, int span) {
        int column = Math.Max(0, start);
        while (column < occupancy.Count) {
            bool available = true;
            for (int offset = 0; offset < span && column + offset < occupancy.Count; offset++) {
                if (occupancy[column + offset] <= 0) continue;
                column += offset + 1;
                available = false;
                break;
            }

            if (available) return column;
        }

        return column;
    }

    private static void EnsureOccupancySize(List<int> occupancy, int size) {
        while (occupancy.Count < size) occupancy.Add(0);
    }

    private static void DecrementOccupancy(IList<int> occupancy) {
        for (int column = 0; column < occupancy.Count; column++) {
            if (occupancy[column] > 0) occupancy[column]--;
        }
    }

    private static int ReadRowSpan(string? value, IReadOnlyList<TableFormattingRow> rows, int rowIndex) {
        if (!HtmlIntegerSemantics.TryParseNonNegativeInteger(value, out int requested) || requested == 1) return 1;
        // Zero spans the rest of the group.
        return CountRowsRemainingInGroup(rows, rowIndex, requested == 0 ? int.MaxValue : requested);
    }

    private static int CountRowsRemainingInGroup(IReadOnlyList<TableFormattingRow> rows, int rowIndex, int limit) {
        IElement? group = rows[rowIndex].GroupElement;
        int count = 0;
        for (int index = rowIndex; count < limit && index < rows.Count && ReferenceEquals(rows[index].GroupElement, group); index++) count++;
        return Math.Max(1, count);
    }

    private static double GetSpanningHeight(IReadOnlyList<TableRowLayout> rows, int rowIndex, int rowSpan, double verticalSpacing) {
        double height = 0D;
        int includedRows = 0;
        for (int offset = 0; offset < rowSpan && rowIndex + offset < rows.Count; offset++) {
            height += rows[rowIndex + offset].Height;
            includedRows++;
        }
        if (includedRows > 1) height += verticalSpacing * (includedRows - 1);
        return height;
    }

    private static bool IsTableCell(IElement element) => string.Equals(element.TagName, "td", StringComparison.OrdinalIgnoreCase) || string.Equals(element.TagName, "th", StringComparison.OrdinalIgnoreCase);

    private string GetTableStructureElementKey(IElement element) =>
        HtmlRenderSemanticGroup.ElementKey(GetSemanticNodeId(element));

    private static int ReadSpan(string? value, int maximum) {
        if (!HtmlIntegerSemantics.TryParsePositiveInteger(value, out int span)) span = 1;
        return Math.Max(1, Math.Min(span, maximum));
    }

    private static HtmlRenderTableHeaderScope ResolveTableHeaderScope(IElement cell) {
        string scope = cell.GetAttribute("scope")?.Trim().ToLowerInvariant() ?? string.Empty;
        if (scope == "row" || scope == "rowgroup") return HtmlRenderTableHeaderScope.Row;
        if (scope == "both") return HtmlRenderTableHeaderScope.Both;
        if (scope.Length == 0 && HtmlAccessibilitySemantics.HasRole(cell, "rowheader")) return HtmlRenderTableHeaderScope.Row;
        return HtmlRenderTableHeaderScope.Column;
    }

    private void ReportUnsupportedTableValues(IElement element, HtmlRenderBoxStyle style) {
        var details = new List<string>(2);
        if (style.UnsupportedCaptionSide.Length > 0) details.Add("caption-side=" + style.UnsupportedCaptionSide);
        if (style.UnsupportedTableLayout.Length > 0) details.Add("table-layout=" + style.UnsupportedTableLayout);
        if (style.UnsupportedBorderCollapse.Length > 0) details.Add("border-collapse=" + style.UnsupportedBorderCollapse);
        if (style.UnsupportedBorderSpacing.Length > 0) details.Add("border-spacing=" + style.UnsupportedBorderSpacing);
        if (details.Count == 0) return;
        _diagnostics.Add(
            ComponentName,
            HtmlRenderDiagnosticCodes.TableValueUnsupported,
            "An unsupported table formatting value used its documented fallback.",
            OfficeDiagnosticSeverity.Warning,
            HtmlRenderStyleResolver.DescribeSource(element),
            string.Join(";", details));
    }

}
