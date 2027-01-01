using System.Globalization;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private const long MaximumCanvasTableGridCells = 262144;

        private void RenderCanvasTable(PdfCanvasTableItem item) {
            ValidateCanvasBox(item.X, item.Y, item.Width, item.Height, "Canvas table");
            TableBlock table = item.Block;
            int columns = GetTableColumnCount(table);
            int rows = table.Cells.Count;
            if (columns == 0 || rows == 0) {
                return;
            }

            long gridCells = (long)columns * rows;
            if (gridCells > MaximumCanvasTableGridCells) {
                throw new InvalidOperationException($"Canvas table grid contains {gridCells} logical cells, exceeding the supported limit of {MaximumCanvasTableGridCells}.");
            }

            PdfTableStyle style = table.GetLayoutStyle(currentOpts);
            ValidateCanvasTableStyle(style, rows, columns);
            style = PreparePairedTableBorders(table, style);
            StringBuilder? pairedBorders = null;
            using TableLineScope lines = CollectTableLines();

            double cellSpacing = GetTableCellSpacing(style);
            double columnGap = cellSpacing;
            double rowGap = cellSpacing;
            int headerRowCount = style.HeaderRowCount;
            int footerStart = rows - style.FooterRowCount;
            double[] columnWidths = ResolveCanvasTableColumnWidths(style, columns, item.Width, columnGap);
            double[] rowHeights = ResolveCanvasTableRowHeights(style, rows, item.Height, rowGap);
            System.Collections.Generic.List<TableCellLayout>[] cellLayoutsByRow = GetTableCellLayoutCache(table, columns).ByRow;
            var rowFontSizes = new double[rows];
            var rowFontSizeScales = new double[rows];
            var rowLeadings = new double[rows];
            for (int rowIndex = 0; rowIndex < rows; rowIndex++) {
                bool rowUsesBold = GetTableRowBold(style, rowIndex, headerRowCount, footerStart);
                double originalRowFontSize = GetTableRowFontSize(style, rowIndex, headerRowCount, footerStart, currentOpts.DefaultFontSize.ToPoints());
                TableRowTextSizing sizing = ResolveTableRowTextSizing(table, style, rowIndex, columns, columnWidths, columnGap, originalRowFontSize, rowUsesBold, currentOpts);
                rowFontSizes[rowIndex] = sizing.FontSize;
                rowFontSizeScales[rowIndex] = sizing.RunFontSizeScale;
                rowLeadings[rowIndex] = GetTableLeading(style, sizing.FontSize);
            }

            double tableWidth = GetTableCellWidth(columnWidths, 0, columns, columnGap);
            double tableHeight = GetTableRowsHeight(rowHeights, 0, rows, rowGap);
            double tableCornerRadius = ResolveTableCornerRadius(
                style.CornerRadius.ToPoints(),
                tableWidth,
                rowHeights[0],
                rowHeights[rowHeights.Length - 1],
                columnWidths[0],
                columnWidths[columnWidths.Length - 1]);
            double xOrigin = item.X;
            double topY = currentOpts.PageHeight.ToPoints() - item.Y;
            double bottomY = topY - item.Height;
            int annotationStart = currentPage!.Annotations.Count;
            int imageStart = currentPage.Images.Count;
            int formFieldStart = currentPage.FormFields.Count;
            bool rotated = item.RotationAngle != 0D;
            if (rotated) {
                BeginRotatedCanvasFrame(item.X, bottomY, item.Width, item.Height, item.RotationAngle);
            }

            pageDirty = true;
            PageStructElement? previousStructureParent = _canvasStructureParentElement;
            PageStructElement? tableStructure = RegisterStructureContainer(
                "Table",
                previousStructureParent,
                alternativeText: style.AltText);
            _canvasStructureParentElement = tableStructure ?? previousStructureParent;
            try {
                if (tableHeight > 0D) DrawBlockShadow(style.Shadow, CreateBoxOutline(tableWidth, tableHeight, tableCornerRadius), xOrigin, topY - tableHeight, opaque: false, onCanvas: true);
                for (int rowIndex = 0; rowIndex < rows; rowIndex++) {
                    PageStructElement? tableParent = _canvasStructureParentElement;
                    PageStructElement? rowStructure = RegisterStructureContainer("TR", tableParent);
                    _canvasStructureParentElement = rowStructure ?? tableParent;
                    try {
                        double rowTop = topY - GetTableRowsHeight(rowHeights, 0, rowIndex, rowGap);
                        double rowBottom = rowTop - rowHeights[rowIndex];
                        bool rowIsHeader = rowIndex < headerRowCount;
                        bool rowIsFooter = rowIndex >= footerStart;
                        bool[] rowFillSkips = GetRowSpanContinuationSkipColumns(table, rowIndex, columns);
                        bool roundTop = tableCornerRadius > 0D && rowIndex == 0;
                        bool roundBottom = tableCornerRadius > 0D && rowIndex == rows - 1;
                        if (roundTop || roundBottom) {
                            BeginRoundedClip(sb, xOrigin, rowBottom, tableWidth, rowHeights[rowIndex], tableCornerRadius, roundTop, roundTop, roundBottom, roundBottom);
                        }
                        DrawCanvasTableRowBackground(style, rowIndex, rowIsHeader, rowIsFooter, xOrigin, rowBottom, columnWidths, columnGap, rowFillSkips, rowHeights[rowIndex]);
                        if (roundTop || roundBottom) { EndRoundedClip(sb); }

                        var cells = cellLayoutsByRow[rowIndex];
                        for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
                            TableCellLayout cell = cells[cellIndex];
                            double cellX = xOrigin + GetCanvasTableColumnsOffset(columnWidths, cell.Column, columnGap);
                            double cellWidth = GetTableCellWidth(columnWidths, cell.Column, cell.ColumnSpan, columnGap);
                            double cellHeight = GetTableCellHeight(rowHeights, rowIndex, cell.RowSpan, rowGap);
                            double cellBottom = rowTop - cellHeight;
                            bool cellTouchesTop = rowIndex == 0;
                            bool cellTouchesBottom = rowIndex + cell.RowSpan >= rows;
                            bool cellTouchesLeft = cell.Column == 0;
                            bool cellTouchesRight = cell.Column + cell.ColumnSpan >= columns;
                            bool clipCellBackground = tableCornerRadius > 0D &&
                                (cellTouchesTop || cellTouchesBottom) && (cellTouchesLeft || cellTouchesRight);
                            if (clipCellBackground) {
                                BeginRoundedClip(sb, cellX, cellBottom, cellWidth, cellHeight, tableCornerRadius,
                                    cellTouchesTop && cellTouchesLeft,
                                    cellTouchesTop && cellTouchesRight,
                                    cellTouchesBottom && cellTouchesRight,
                                    cellTouchesBottom && cellTouchesLeft);
                            }
                            DrawCanvasTableCellBackground(style, rowIndex, cell.Column, rowIsHeader, rowIsFooter, cellX, cellBottom, cellWidth, cellHeight);
                            if (clipCellBackground) { EndRoundedClip(sb); }
                        }

                        DrawTableCellDataBars(
                            sb,
                            currentPage!.Shadings,
                            style,
                            cells,
                            rowIndex,
                            columns,
                            xOrigin,
                            rowTop,
                            rowBottom,
                            rowHeights[rowIndex],
                            columnWidths,
                            columnGap,
                            rowHeights,
                            rowGap,
                            wholeRowSegment: true,
                            startLine: 0,
                            rowFillSkips,
                            artifact: true);
                        DrawTableCellIcons(
                            sb,
                            style,
                            cells,
                            rowIndex,
                            columns,
                            xOrigin,
                            rowTop,
                            rowBottom,
                            rowHeights[rowIndex],
                            columnWidths,
                            columnGap,
                            rowHeights,
                            rowGap,
                            wholeRowSegment: true,
                            startLine: 0,
                            rowFillSkips,
                            artifact: true);
                        for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
                            TableCellLayout cell = cells[cellIndex];
                            double cellX = xOrigin + GetCanvasTableColumnsOffset(columnWidths, cell.Column, columnGap);
                            double cellWidth = GetTableCellWidth(columnWidths, cell.Column, cell.ColumnSpan, columnGap);
                            double cellHeight = GetTableCellHeight(rowHeights, rowIndex, cell.RowSpan, rowGap);
                            double cellBottom = rowTop - cellHeight;
                            bool rowUsesBold = GetTableRowBold(style, rowIndex, headerRowCount, footerStart);
                            bool cellTouchesTop = rowIndex == 0;
                            bool cellTouchesBottom = rowIndex + cell.RowSpan >= rows;
                            bool cellTouchesLeft = cell.Column == 0;
                            bool cellTouchesRight = cell.Column + cell.ColumnSpan >= columns;

                            _diagnosticCellAddress = currentOpts.TableCellDiagnosticSummary != null ? style.DiagnosticCellAddress?.Invoke(rowIndex, cell.Column) : null;
                            try {
                                RenderCanvasTableCellText(item, style, cell, rowIndex, cell.Column, rowIsHeader, rowIsFooter, rowUsesBold, cellX, rowTop, cellBottom, cellWidth, cellHeight, rowFontSizes[rowIndex], rowLeadings[rowIndex], rowFontSizeScales[rowIndex], item.Y + GetTableRowsHeight(rowHeights, 0, rowIndex, rowGap));
                            } finally {
                                _diagnosticCellAddress = null;
                            }
                            DrawCanvasTableCellBorder(
                                ref pairedBorders,
                                style,
                                cell,
                                rowIndex,
                                cell.Column,
                                cellX,
                                cellBottom,
                                cellWidth,
                                cellHeight,
                                tableCornerRadius,
                                cellTouchesTop && cellTouchesLeft,
                                cellTouchesTop && cellTouchesRight,
                                cellTouchesBottom && cellTouchesRight,
                                cellTouchesBottom && cellTouchesLeft,
                                GetCellBorderSegmentLengths(rowHeights, rowIndex, cell.RowSpan, rowGap),
                                GetCellBorderSegmentLengths(columnWidths, cell.Column, cell.ColumnSpan, columnGap));
                        }
                    } finally {
                        _canvasStructureParentElement = tableParent;
                    }
                }
            } finally {
                _canvasStructureParentElement = previousStructureParent;
            }

            if (style.BorderColor is not null && style.BorderWidth.ToPoints() > 0D) {
                DrawCanvasTableGrid(table, style, columns, rows, xOrigin, topY, tableHeight, tableCornerRadius, columnWidths, rowHeights, columnGap, rowGap, cellLayoutsByRow);
            }

            if (pairedBorders != null) sb.Append(pairedBorders);
            FlushTableLines();
            if (rotated) {
                new ContentStreamBuilder(sb)
                    .RestoreState();
                RotateCanvasPageImages(currentPage!.Images, imageStart, item.X, bottomY, item.Width, item.Height, item.RotationAngle);
                RotateCanvasFormFields(currentPage.FormFields, formFieldStart, item.X, bottomY, item.Width, item.Height, item.RotationAngle);
                RotateCanvasLinkAnnotations(currentPage!.Annotations, annotationStart, item.X, bottomY, item.Width, item.Height, item.RotationAngle);
            }

            DrawDebugCanvasItemBox(item.X, bottomY, item.Width, item.Height);
            // The next page has its own table, so the cells' layouts need not stay until the document is written.
            table.WriterCellLayouts = null;
        }

        private static void ValidateCanvasTableStyle(PdfTableStyle style, int rows, int columns) {
            ValidateTableRoleRowCounts(style, rows);
            ValidateTableCellStyleCoordinates(style, rows, columns);
            ValidateTableColumnStyleBounds(style, columns);
            ValidateTableRowStyleBounds(style, rows);
            if (style.CellSpacing.ToPoints() * Math.Max(0, columns - 1) >= double.MaxValue ||
                style.CellSpacing.ToPoints() * Math.Max(0, rows - 1) >= double.MaxValue) {
                throw new ArgumentException("Canvas table cell spacing must be finite.");
            }
        }

        private static double[] ResolveCanvasTableColumnWidths(PdfTableStyle style, int columns, double width, double columnGap) {
            double innerWidth = width - Math.Max(0, columns - 1) * columnGap;
            if (innerWidth <= 0.001D || double.IsNaN(innerWidth) || double.IsInfinity(innerWidth)) {
                throw new ArgumentException("Canvas table cell spacing must leave a positive table width.");
            }

            var widths = new double[columns];
            double total = 0D;
            bool allFixed = style.ColumnWidths != null && style.ColumnWidths.Count >= columns;
            for (int column = 0; column < columns; column++) {
                double? fixedWidth = style.ColumnWidths != null &&
                    column < style.ColumnWidths.Count &&
                    style.ColumnWidths[column].HasValue
                        ? style.ColumnWidths[column]!.Value.ToPoints()
                        : (double?)null;
                if (!fixedWidth.HasValue) {
                    allFixed = false;
                    break;
                }

                widths[column] = fixedWidth.Value;
                total += fixedWidth.Value;
            }

            if (allFixed && total > 0D) {
                double scale = innerWidth / total;
                for (int column = 0; column < columns; column++) {
                    widths[column] *= scale;
                }

                return widths;
            }

            double equalWidth = innerWidth / columns;
            for (int column = 0; column < columns; column++) {
                widths[column] = equalWidth;
            }

            return widths;
        }

        private static double[] ResolveCanvasTableRowHeights(PdfTableStyle style, int rows, double height, double rowGap) {
            double innerHeight = height - Math.Max(0, rows - 1) * rowGap;
            if (innerHeight <= 0.001D || double.IsNaN(innerHeight) || double.IsInfinity(innerHeight)) {
                throw new ArgumentException("Canvas table cell spacing must leave a positive table height.");
            }

            var heights = new double[rows];
            double total = 0D;
            bool allFixed = (style.FixedRowHeights != null && style.FixedRowHeights.Count >= rows) ||
                (style.RowMinHeights != null && style.RowMinHeights.Count >= rows);
            for (int row = 0; row < rows; row++) {
                double? fixedHeight = GetTableRowFixedHeight(style, row);
                if (!fixedHeight.HasValue &&
                    style.RowMinHeights != null &&
                    row < style.RowMinHeights.Count &&
                    style.RowMinHeights[row].HasValue &&
                    style.RowMinHeights[row]!.Value.ToPoints() > 0D) {
                    fixedHeight = style.RowMinHeights[row]!.Value.ToPoints();
                }

                if (!fixedHeight.HasValue) {
                    allFixed = false;
                    break;
                }

                heights[row] = fixedHeight.Value;
                total += fixedHeight.Value;
            }

            if (allFixed && total > 0D) {
                double scale = innerHeight / total;
                for (int row = 0; row < rows; row++) {
                    heights[row] *= scale;
                }

                return heights;
            }

            double equalHeight = innerHeight / rows;
            for (int row = 0; row < rows; row++) {
                heights[row] = equalHeight;
            }

            return heights;
        }

        private void DrawCanvasTableRowBackground(PdfTableStyle style, int rowIndex, bool rowIsHeader, bool rowIsFooter, double x, double y, double[] columnWidths, double columnGap, bool[] skipColumns, double height) {
            global::OfficeIMO.OfficeColor? fill = rowIsHeader
                ? style.HeaderFill
                : rowIsFooter
                    ? style.FooterFill
                    : ((rowIndex - style.HeaderRowCount) % 2 == 1 ? style.BandedRowFill : null);
            if (fill.HasValue) {
                DrawTableRowFill(sb, fill.Value, x, columnWidths, columnGap, y, height, skipColumns, true);
            }
        }

        private void DrawCanvasTableCellBackground(PdfTableStyle style, int rowIndex, int columnIndex, bool rowIsHeader, bool rowIsFooter, double x, double y, double width, double height) {
            global::OfficeIMO.OfficeColor? fill = null;
            if (style.BodyColumnFills != null &&
                !rowIsHeader &&
                !rowIsFooter &&
                columnIndex < style.BodyColumnFills.Count) {
                fill = style.BodyColumnFills[columnIndex];
            }

            if (style.CellFills != null && style.CellFills.TryGetValue((rowIndex, columnIndex), out global::OfficeIMO.OfficeColor cellFill)) {
                fill = cellFill;
            }

            if (fill.HasValue) {
                DrawRowFill(sb, fill.Value, x, y, width, height, true);
            }
        }

        // Kept out of the cell painter, so only a cell with objects allocates their closures.
        private Action<PageImage> CanvasTableImageWriter(TableCellContentFrame? clip) => image => WriteTableCellViewportImage(image, clip);
        private Action<PageImage, OfficeIMO.Drawing.OfficeShadow?> CanvasTableImageShadowWriter(TableCellContentFrame? clip) =>
            (image, shadow) => DrawImageShadow(image, shadow, onCanvas: true, clip);

        /// <summary>How many lines of a cell start within its height, measured from the first line at the top.</summary>
        private static int CountLinesStartingInCell(TableCellTextLayout lines, double height, double leading) {
            double top = 0D;
            for (int index = 0; index < lines.LineCount; index++) {
                double line = GetRichLineHeight(lines.LineHeights, index, leading);
                // A line of which less than a twentieth fits is left out.
                if (index > 0 && height - top < line * 0.05D) return index;
                top += line;
            }
            return Math.Max(1, lines.LineCount);
        }

        private void RenderCanvasTableCellText(PdfCanvasTableItem item, PdfTableStyle style, TableCellLayout cell, int rowIndex, int columnIndex, bool rowIsHeader, bool rowIsFooter, bool rowUsesBold, double cellX, double cellTop, double cellBottom, double cellWidth, double cellHeight, double fontSize, double leading, double runFontSizeScale, double cellYFromTop) {
            string headerScope = GetTableCellHeaderScope(style, rowIndex, columnIndex, rowIsHeader);
            bool cellIsHeader = headerScope.Length != 0;
            double textClipBleed = GetTableCellClipBleed(style, currentOpts);
            TableCellContentFrame contentFrame = GetTableCellContentFrame(cell, cellX, cellTop, cellWidth, cellHeight);
            if (cell.TextRotation != 0) {
                OfficeAlignment orientedAlign = GetTableCellAlignment(style, rowIndex, columnIndex, cell.ColumnSpan, cell.Text);
                global::OfficeIMO.OfficeColor? orientedColor = rowIsHeader ? style.HeaderTextColor : rowIsFooter ? style.FooterTextColor : style.TextColor;
                var orientedParagraph = RichParagraphBlock.ForSnapshot(StripRunLinksWhenCellLinked(cell.Runs, cell.LinkUri, cell.LinkDestinationName), MapTableCellAlignment(orientedAlign), orientedColor);
                string orientedRole = cellIsHeader ? "TH" : "TD";
                int? orientedId = RegisterTextStructureElement(orientedRole, _canvasStructureParentElement, headerScope, cell.ColumnSpan, cell.RowSpan);
                RenderOrientedTableCellContent(cell, style, rowIndex, columnIndex, contentFrame, cellX, cellTop, cellWidth, cellHeight,
                    GetTableRowFont(currentOpts, rowUsesBold), fontSize, leading, runFontSizeScale, orientedParagraph, orientedRole, orientedId,
                    diagnosticTransform: CreateCanvasRotationTransform(item.X, currentOpts.PageHeight.ToPoints() - item.Y - item.Height, item.Width, item.Height, item.RotationAngle));
                MarkRichFonts(cell.Runs, forceBold: rowUsesBold);
                AddTableCellNamedDestinationName(cell.NamedDestinationName, cellTop, orientedId);
                if (HasCellLinkTarget(cell.LinkUri, cell.LinkDestinationName))
                    currentPage!.Annotations.Add(new LinkAnnotation { X1 = cellX, Y1 = cellBottom, X2 = cellX + cellWidth, Y2 = cellTop,
                        Uri = cell.LinkUri, DestinationName = cell.LinkDestinationName, Contents = cell.LinkContents ?? cell.Text });
                return;
            }

            PdfStandardFont cellFont = GetTableRowFont(currentOpts, rowUsesBold);
            double padLeft = GetTableCellPaddingLeft(style, rowIndex, columnIndex);
            double padRight = GetTableCellPaddingRight(style, rowIndex, columnIndex);
            double padTop = GetTableCellPaddingTop(style, rowIndex, columnIndex);
            double padBottom = GetTableCellPaddingBottom(style, rowIndex, columnIndex);
            double innerWidth = Math.Max(1D, contentFrame.Width - padLeft - padRight);
            double availableHeight = Math.Max(0D, contentFrame.Height - padTop - padBottom);
            TableCellTextLayout lines = TableTextLayouts.Create(cell, innerWidth, cellFont, fontSize, leading, runFontSizeScale, style.MinimumShrinkFontSize?.ToPoints() ?? 6D, style.AutoFitWidthUsesContentMinimum);
            int lineCount = Math.Max(1, lines.LineCount);
            double contentHeight = MeasureTableCellContentHeight(cell, lines, 0, lineCount, leading, innerWidth);
            if (contentHeight > availableHeight + 0.01D) {
                item.DiagnosticHandler?.Invoke(new PdfLayoutDiagnostic(
                    PdfLayoutDiagnosticKind.ClippedContent,
                    "PdfCanvasTableCell",
                    "The PDF table render pass clipped cell text because wrapped content exceeded the available cell area.",
                    global::OfficeIMO.OfficeLength.Points(cellX),
                    global::OfficeIMO.OfficeLength.Points(cellYFromTop),
                    global::OfficeIMO.OfficeLength.Points(cellWidth),
                    global::OfficeIMO.OfficeLength.Points(cellHeight)));
            }

            double verticalOffset = 0D;
            OfficeTextVerticalAlignment verticalAlign = GetTableCellVerticalAlignment(style, rowIndex, columnIndex, cell.ColumnSpan);
            if (verticalAlign == OfficeTextVerticalAlignment.Center) {
                verticalOffset = GetCenteredTableCellOffset(availableHeight, contentHeight,
                    GetTrailingLineSpacing(style, cell, lines, 0, lineCount, leading));
            } else if (verticalAlign == OfficeTextVerticalAlignment.Bottom) {
                verticalOffset = Math.Max(0D, availableHeight - contentHeight);
            }

            ReportFlowTableCellDiagnostics(style, cell, lines, rowIndex, 0, lineCount, lineCount,
                cellX, cellTop, cellWidth, cellHeight, leading, innerWidth, verticalOffset, includeObjects: true,
                assessPageBounds: item.RotationAngle == 0D);

            double firstBaseline = contentFrame.Top - padTop - verticalOffset - lines.TopSpacing - GetAscenderForOptions(cellFont, fontSize, currentOpts) + style.RowBaselineOffset.ToPoints();
            double lineSpread = 0D;
            if (style.CellLinePlacements != null && style.CellLinePlacements.TryGetValue((rowIndex, columnIndex), out PdfCellLinePlacement placement)) {
                if (placement.SpreadsLines && lineCount > 1) {
                    firstBaseline += verticalOffset;
                    verticalOffset = 0D;
                    lineSpread = Math.Max(0D, availableHeight - contentHeight) / (lineCount - 1);
                } else if (cell.Viewport == null && verticalAlign == OfficeTextVerticalAlignment.Bottom && placement.Baseline is double room) {
                    // The lines after these lie below the cell, where the clip hides them and the text stays searchable.
                    int shownLines = CountLinesStartingInCell(lines, availableHeight, leading);
                    double lastBaseline = firstBaseline;
                    for (int index = 0; index < shownLines - 1; index++) lastBaseline -= GetRichLineHeight(lines.LineHeights, index, leading);
                    if (lines.LineCount > 0) lastBaseline = AdjustRichLineBaseline(lastBaseline, lines.Lines[shownLines - 1], currentOpts, fontSize, cellFont);
                    double drop = lastBaseline - (contentFrame.Top - contentFrame.Height + padBottom + room);
                    firstBaseline -= drop;
                    verticalOffset += drop;
                }
            }
            // As in flow tables, only dropping viewport lines needs copies of the laid-out lists.
            bool omitsLines = cell.Viewport != null || style.PreservesPartialLinesInRow(rowIndex);
            bool wholeCell = !omitsLines && IsWholeTableCellSlice(lines, 0, lineCount);
            var visibleLines = wholeCell ? lines.Lines : SliceTableCellLines(lines, 0, lineCount);
            var visibleHeights = wholeCell && lineSpread == 0D ? lines.LineHeights : SliceTableCellLineHeights(lines, 0, lineCount, leading);
            for (int index = 0; lineSpread > 0D && index < lineCount - 1; index++) visibleHeights[index] += lineSpread;
            var visibleAlignments = wholeCell ? lines.LineAlignments : SliceTableCellLineAlignments(lines, 0, lineCount);
            var visibleXOffsets = wholeCell ? lines.LineXOffsets : SliceTableCellLineXOffsets(lines, 0, lineCount);
            var visibleWidths = wholeCell ? lines.LineWidths : SliceTableCellLineWidths(lines, 0, lineCount, innerWidth);
            string? linkUri = cell.LinkUri;
            string? linkDestinationName = cell.LinkDestinationName;
            string? linkContents = cell.LinkContents;
            if (cell.LinkUri != null || cell.LinkDestinationName != null) {
                visibleLines = StripRichLineLinksWhenCellLinked(visibleLines, linkUri, linkDestinationName);
            }

            OfficeAlignment alignment = GetTableCellAlignment(style, rowIndex, columnIndex, cell.ColumnSpan, cell.Text);
            global::OfficeIMO.OfficeColor? textColor = rowIsHeader ? style.HeaderTextColor : rowIsFooter ? style.FooterTextColor : style.TextColor;
            var paragraph = RichParagraphBlock.ForSnapshot(StripRunLinksWhenCellLinked(cell.Runs, linkUri, linkDestinationName), MapTableCellAlignment(alignment), textColor);
            TableCellContentFrame inkClip = GetTableCellInkClipFrame(style, rowIndex, columnIndex, cellX, cellTop, cellWidth, cellHeight);
            if (cell.Viewport == null)
                ReportFullyClippedFrameLine("table-cell-content-clipped", PaintDiagnosticSource.TableCell(rowIndex, columnIndex),
                    visibleLines, visibleHeights, firstBaseline, fontSize, leading, cellFont,
                    inkClip.Top - inkClip.Height - textClipBleed, inkClip.Height + textClipBleed * 2D,
                    cellX, cellTop, cellWidth, cellHeight);
            ReportRichPaintDiagnostics(PaintDiagnosticCodes.TableCell, PaintDiagnosticSource.TableCell(rowIndex, columnIndex), paragraph,
                visibleLines, visibleHeights, firstBaseline, fontSize, leading, contentFrame.Left + padLeft, innerWidth,
                new TableCellContentFrame(inkClip.Left - textClipBleed, inkClip.Top + textClipBleed,
                    inkClip.Width + 2D * textClipBleed, inkClip.Height + 2D * textClipBleed),
                alignments: visibleAlignments, offsets: visibleXOffsets, widths: visibleWidths, baselineFont: cellFont,
                localTransform: CreateCanvasRotationTransform(item.X, currentOpts.PageHeight.ToPoints() - item.Y - item.Height, item.Width, item.Height, item.RotationAngle));
            if (omitsLines)
                OmitInvisibleTableCellViewportLines(visibleLines, visibleHeights, visibleAlignments, visibleXOffsets, visibleWidths,
                    paragraph.Alignment, firstBaseline, contentFrame.Left + padLeft, innerWidth,
                    inkClip.Left, inkClip.Top - inkClip.Height, inkClip.Width, inkClip.Height, leading, fontSize, currentOpts, cellFont);
            int? markedContentId = RegisterTextStructureElement(
                cellIsHeader ? "TH" : "TD",
                _canvasStructureParentElement,
                headerScope,
                cell.ColumnSpan,
                cell.RowSpan);
            if (CanWriteRichLinesDirectly(paragraph, visibleLines, markedContentId))
                WriteClippedRichLinesDirectly(sb, _directLineClip ??= new ContentStreamBuilder(sb), _directLineText ??= new ContentStreamBuilder(sb),
                    paragraph, visibleLines, visibleHeights, currentOpts, firstBaseline, fontSize, leading,
                    inkClip.Left - textClipBleed, inkClip.Top - inkClip.Height - textClipBleed,
                    inkClip.Width + (textClipBleed * 2D), inkClip.Height + (textClipBleed * 2D),
                    contentFrame.Left + padLeft, innerWidth, visibleAlignments, visibleXOffsets, visibleWidths, cellFont);
            else WriteClippedRichParagraph(
                sb,
                paragraph,
                visibleLines,
                visibleHeights,
                currentOpts,
                firstBaseline,
                fontSize,
                leading,
                currentPage!.Annotations,
                inkClip.Left - textClipBleed,
                inkClip.Top - inkClip.Height - textClipBleed,
                inkClip.Width + (textClipBleed * 2D),
                inkClip.Height + (textClipBleed * 2D),
                contentFrame.Left + padLeft,
                innerWidth,
                structureType: cellIsHeader ? "TH" : "TD",
                markedContentId: markedContentId,
                structurePage: currentPage,
                lineAlignments: visibleAlignments,
                lineXOffsets: visibleXOffsets,
                lineWidths: visibleWidths, baselineFont: cellFont, barClipFrame: inkClip, suppressInlineAccessibility: _suppressCanvasAccessibilityWrappers);
            MarkRichFonts(cell.Runs, ref lines.FontUse, forceBold: rowUsesBold);
            AddTableCellNamedDestinationName(cell.NamedDestinationName, cellTop, markedContentId);
            if (cell.Images.Count > 0 || cell.CheckBoxes.Count > 0 || cell.FormFields.Count > 0) {
                if (CanRenderTableCellCheckBoxInline(cell, lines, 0, lineCount)) {
                    RenderTableCellInlineCheckBox(currentPage!, cell, alignment, lines.Lines[0], cellX + padLeft, innerWidth, AdjustRichLineBaseline(firstBaseline, lines.Lines[0], currentOpts, fontSize, cellFont));
                } else {
                    double textHeight = MeasureTableCellTextHeight(lines, 0, lineCount, leading);
                    double formFieldTop = contentFrame.Top - padTop - verticalOffset - (string.IsNullOrEmpty(cell.Text) ? 0D : textHeight + TableCellCheckBoxGap);
                    TableCellContentFrame? clip = cell.Viewport == null ? null : new TableCellContentFrame(cellX, cellTop, cellWidth, cellHeight);
                    RenderTableCellObjects(
                        currentPage!,
                        cell,
                        alignment,
                        contentFrame.Left + padLeft,
                        innerWidth,
                        formFieldTop,
                        CanvasTableImageWriter(clip), clip, CanvasTableImageShadowWriter(clip));
                }
            }

            if (HasCellLinkTarget(linkUri, linkDestinationName)) {
                currentPage!.Annotations.Add(new LinkAnnotation {
                    X1 = cellX + padLeft - textClipBleed,
                    Y1 = cellBottom - textClipBleed,
                    X2 = cellX + cellWidth - padRight + textClipBleed,
                    Y2 = cellTop + textClipBleed,
                    Uri = linkUri,
                    DestinationName = linkDestinationName,
                    Contents = linkContents ?? cell.Text
                });
            }
        }

        private void DrawCanvasTableCellBorder(ref StringBuilder? pairedBorders, PdfTableStyle style, TableCellLayout cell, int rowIndex, int columnIndex, double x, double y, double width, double height, double cornerRadius, bool topLeft, bool topRight, bool bottomRight, bool bottomLeft, double[]? rowSegmentHeights, double[]? columnSegmentWidths) {
            if (style.CellBorders != null &&
                style.CellBorders.TryGetValue((rowIndex, columnIndex), out PdfCellBorder? border) &&
                HasRenderableCellBorder(border)) {
                StringBuilder borderOutput = HasPairedCellBorder(border) ? pairedBorders ??= new StringBuilder() : sb;
                if (!border.HasHiddenSegments && cornerRadius > 0D && (topLeft || topRight || bottomRight || bottomLeft)) {
                    double outerBorderWidth = style.BorderColor is not null && style.BorderWidth.ToPoints() > 0D ? style.BorderWidth.ToPoints() : 0D;
                    DrawRoundedCellBorder(borderOutput, border, x, y, width, height, cornerRadius, outerBorderWidth, topLeft, topRight, bottomRight, bottomLeft, true, GetTableCellDiagonalFrame(cell, x, y, width, height));
                } else {
                    DrawCellBorder(borderOutput, border, x, y, width, height, true, rowSegmentHeights, columnSegmentWidths, GetTableCellDiagonalFrame(cell, x, y, width, height));
                }
            }
        }

        private void DrawCanvasTableGrid(TableBlock table, PdfTableStyle style, int columns, int rows, double x, double topY, double height, double cornerRadius, double[] columnWidths, double[] rowHeights, double columnGap, double rowGap, System.Collections.Generic.IReadOnlyList<TableCellLayout>[] cellLayoutsByRow) {
            global::OfficeIMO.OfficeColor color = style.BorderColor!.Value;
            double width = style.BorderWidth.ToPoints();
            double tableWidth = GetTableCellWidth(columnWidths, 0, columns, columnGap);
            DrawRoundedRowRect(sb, color, width, x, topY - height, tableWidth, height, cornerRadius, true, true, true, true, true);
            bool[][] verticalBoundarySkips = GetCanvasTableVerticalBoundarySkips(cellLayoutsByRow, rows, columns);

            double lineX = x;
            for (int column = 0; column < columns - 1; column++) {
                lineX += columnWidths[column];
                for (int row = 0; row < rows; row++) {
                    if (verticalBoundarySkips[column][row]) {
                        continue;
                    }

                    double lineTop = topY - GetTableRowsHeight(rowHeights, 0, row, rowGap);
                    double lineBottom = lineTop - rowHeights[row];
                    DrawTableVerticalLine(sb, color, width, lineX, lineTop, lineBottom, true);
                }

                lineX += columnGap;
            }

            double lineY = topY;
            for (int row = 0; row < rows - 1; row++) {
                lineY -= rowHeights[row];
                bool[] skips = GetRowSpanBoundarySkipColumns(table, row, columns);
                DrawTableHorizontalLine(sb, color, width, x, columnWidths, columnGap, lineY, skips, true);
                lineY -= rowGap;
            }
        }

        private static bool[][] GetCanvasTableVerticalBoundarySkips(System.Collections.Generic.IReadOnlyList<TableCellLayout>[] cellLayoutsByRow, int rows, int columns) {
            var deltas = new int[Math.Max(0, columns - 1)][];
            for (int boundary = 0; boundary < deltas.Length; boundary++) {
                deltas[boundary] = new int[rows + 1];
            }

            for (int row = 0; row < rows; row++) {
                System.Collections.Generic.IReadOnlyList<TableCellLayout> cells = cellLayoutsByRow[row];
                for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
                    TableCellLayout cell = cells[cellIndex];
                    int endRow = Math.Min(rows, row + cell.RowSpan);
                    int endBoundary = Math.Min(columns - 1, cell.Column + cell.ColumnSpan - 1);
                    for (int boundary = cell.Column; boundary < endBoundary; boundary++) {
                        deltas[boundary][row]++;
                        deltas[boundary][endRow]--;
                    }
                }
            }

            var skips = new bool[deltas.Length][];
            for (int boundary = 0; boundary < deltas.Length; boundary++) {
                skips[boundary] = new bool[rows];
                int active = 0;
                for (int row = 0; row < rows; row++) {
                    active += deltas[boundary][row];
                    skips[boundary][row] = active > 0;
                }
            }

            return skips;
        }

        private static double GetCanvasTableColumnsOffset(double[] columnWidths, int column, double columnGap) {
            double offset = 0D;
            for (int index = 0; index < column; index++) {
                offset += columnWidths[index] + columnGap;
            }

            return offset;
        }
    }
}
