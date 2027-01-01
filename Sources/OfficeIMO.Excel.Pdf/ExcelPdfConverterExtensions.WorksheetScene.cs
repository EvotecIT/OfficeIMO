using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static (double Left, double Top, double Right, double Bottom) WorksheetImageBounds(WorksheetImageExportData image) =>
            OfficeGeometry.GetRotatedRectangleBounds(image.OffsetXPoints, image.OffsetYPoints, image.WidthPoints,
                image.HeightPoints, image.RotationDegrees, image.OffsetXPoints + image.WidthPoints / 2,
                image.OffsetYPoints + image.HeightPoints / 2);

        private const double WorksheetHeadingHeight = 22D;
        private const double WorksheetEdgeBorderRoom = 1.5D;
        private const int MaximumKeptChartRenderings = 32;

        private static void AddWorksheetCanvasPages(
            PdfCore.PdfDocument pdf,
            ExcelDocument document,
            IReadOnlyList<WorksheetPdfExportPlan> plans,
            ExcelPdfExportOptions options,
            IReadOnlyDictionary<string, string> sheetDestinations,
            IReadOnlyDictionary<string, string> cellDestinations,
            PdfCore.PdfStandardFont defaultFontFamily,
            string? workbookPath) {
            WorksheetPdfExportPlan firstPlan = plans[0];
            global::OfficeIMO.OfficePageSize pageSize = GetEffectivePageSize(options, firstPlan.PageSetup);
            global::OfficeIMO.OfficeInsets margins = GetEffectiveMargins(options, firstPlan.PageSetup);
            double headingHeight = options.IncludeSheetHeadings ? WorksheetHeadingHeight : 0D;
            double availableWidth = Math.Max(1D, pageSize.Width.ToPoints() - margins.Left.ToPoints() - margins.Right.ToPoints());
            double availableHeight = Math.Max(1D, pageSize.Height.ToPoints() - margins.Top.ToPoints() - margins.Bottom.ToPoints() - headingHeight);
            ExcelDateSystem dateSystem = document.DateSystem;
            pdf.Page(page => {
                ApplyWorksheetPageSetup(page, firstPlan.PageSetup, options);
                var repeatedTitles = new RepeatedTitleAllowance(options);
                WorksheetPrintGrid? printGrid = WorksheetPrintGrid.Create(document, plans);
                // Excel prints all areas of a sheet, and its header and footer, at the smallest scale that one of them needs.
                double worksheetScale = plans.Min(area => ResolveWorksheetPlanScale(area, repeatedTitles, area.ExportData.Values.GetLength(1), availableWidth, availableHeight, printGrid));
                if (printGrid != null) {
                    (double headingsWidth, double headingsHeight) = printGrid.Room(worksheetScale);
                    availableWidth = Math.Max(1D, availableWidth - headingsWidth);
                    availableHeight = Math.Max(1D, availableHeight - headingsHeight);
                }
                ApplyWorksheetHeaderFooter(page, firstPlan.HeaderFooter, firstPlan.SheetName, workbookPath, options, firstPlan.PageSetup, worksheetScale);
                for (int areaIndex = 0; areaIndex < plans.Count; areaIndex++) {
                    WorksheetPdfExportPlan plan = plans[areaIndex];
                    int columns = plan.ExportData.Values.GetLength(1);
                    IReadOnlyList<TableChunk> chunks = plan.HasTable
                        ? CreateWorksheetSceneChunks(plan, options, repeatedTitles, columns, availableWidth, availableHeight, worksheetScale)
                        : new[] { new TableChunk(Array.Empty<int>(), 0, 0, 0) };
                    // Vertical pages share the same column projection. Keep one per horizontal
                    // segment for this print area instead of copying all source rows on every page.
                    if (areaIndex > 0) page.Content(content => content.Item(item => item.PageBreak()));
                    page.Content(content => content.Item(item => item.Bookmark(plan.BookmarkName)));
                    IReadOnlyList<WorksheetScenePage> pages = CreateWorksheetScenePages(plan, chunks, options,
                        availableWidth, availableHeight, worksheetScale);
                    bool composeWhileSaving = ComposesPagesWhileSaving(options);
                    for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
                        if (pageIndex > 0) page.Content(content => content.Item(item => item.PageBreak()));
                        WorksheetScenePage scenePage = pages[pageIndex];
                        WorksheetSceneTile tile = scenePage.Tile;
                        bool firstPageForSheet = areaIndex == 0 && pageIndex == 0;
                        void Compose(PdfCore.PdfPageCanvas canvas, bool chartsOnly) => RenderWorksheetScene(
                            canvas, plan, scenePage.Chunk, options, sheetDestinations, cellDestinations,
                            defaultFontFamily, margins, availableWidth, availableHeight, worksheetScale,
                            headingHeight, firstPageForSheet, dateSystem,
                            tile.OffsetX, tile.OffsetY, tile.Width, tile.Height, chartsOnly: chartsOnly, printGrid: printGrid);
                        if (!composeWhileSaving) {
                            page.Canvas(canvas => Compose(canvas, chartsOnly: false));
                            continue;
                        }
                        // Drawing a chart can report findings, which belong to the conversion. New charts are drawn now for those
                        // and dropped, then drawn again with the rest of their page when the writer reaches it.
                        if (tile.HasCharts && plan.ReportedCharts.Count < plan.Charts.Count) {
                            options.CancellationToken.ThrowIfCancellationRequested();
                            Compose(new PdfCore.PdfPageCanvas(), chartsOnly: true);
                        }
                        page.DeferredCanvas(canvas => Compose(canvas, chartsOnly: false));
                    }
                }
            });
        }

        /// <summary>
        /// Whether pages are composed when the PDF writer reaches them and then dropped, instead of before the first is written.
        /// Fitting numbers to custom insets reports findings, which belong to the conversion, so a workbook with custom insets
        /// is composed up front.
        /// </summary>
        private static bool ComposesPagesWhileSaving(ExcelPdfExportOptions options) =>
            options.SavesModelOnce && options.WorksheetCellInsets == null;

        private static void RenderWorksheetScene(
            PdfCore.PdfPageCanvas canvas,
            WorksheetPdfExportPlan plan,
            TableChunk chunk,
            ExcelPdfExportOptions options,
            IReadOnlyDictionary<string, string> sheetDestinations,
            IReadOnlyDictionary<string, string> cellDestinations,
            PdfCore.PdfStandardFont defaultFontFamily,
            global::OfficeIMO.OfficeInsets margins,
            double availableWidth,
            double availableHeight,
            double worksheetScale,
            double headingHeight,
            bool firstPageForSheet,
            ExcelDateSystem dateSystem,
            double tileOffsetX = 0D,
            double tileOffsetY = 0D, double tileWidth = double.PositiveInfinity, double tileHeight = double.PositiveInfinity,
            PositionedWorksheetGrid? positioned = null, bool chartsOnly = false, WorksheetPrintGrid? printGrid = null) {
            (double gridRoomX, double gridRoomY) = printGrid?.Room(worksheetScale) ?? (0D, 0D);
            // The row headings of a right-to-left sheet stand at the right of its cells.
            double pageLeft = margins.Left.ToPoints() + (plan.RightToLeft ? 0D : gridRoomX);
            double sceneX = pageLeft + (positioned?.Left ?? 0D);
            double sceneY = margins.Top.ToPoints() + headingHeight + gridRoomY + (positioned?.Top ?? 0D);
            double pageBottom = sceneY + availableHeight;
            if (firstPageForSheet) {
                canvas.Outline(plan.SheetName, 1, positioned == null ? margins.Top : OfficeLength.Points(sceneY));
            }

            if (headingHeight > 0D) {
                canvas.Text(
                    new[] { PdfCore.PdfTextRun.Create(plan.SheetName, fontSize: global::OfficeIMO.OfficeLength.Points(15D)).Bold() },
                    PdfCore.PdfCanvasTextStructureRole.Heading1,
                    margins.Left,
                    margins.Top,
                    global::OfficeIMO.OfficeLength.Points(availableWidth),
                    global::OfficeIMO.OfficeLength.Points(headingHeight),
                    fontSize: global::OfficeIMO.OfficeLength.Points(15D));
            }

            IReadOnlyList<double> columnWidths = positioned == null ? CreateWorksheetSceneColumnWidths(plan, chunk) : positioned.ColumnWidths;
            IReadOnlyList<double> paintColumnWidths = plan.RightToLeft ? columnWidths.AsEnumerable().Reverse().ToArray() : columnWidths;
            IReadOnlyList<double> rowHeights = positioned == null ? CreateWorksheetSceneRowHeights(plan, chunk) : positioned.RowHeights;
            double tableWidth = Math.Max(1D, columnWidths.Sum());
            double tableHeight = Math.Max(1D, rowHeights.Sum());
            WorksheetSceneBounds objectBounds = MeasureWorksheetObjects(plan, chunk, columnWidths, rowHeights);
            // Media anchored outside a print/export range is filtered while the plan is built.
            // Retained objects therefore belong to this scene and must contribute their full
            // authored extent; clipping them to the final cell boundary can leave only a chart
            // title or a thin image strip visible when the anchor is in the last exported row.
            double unscaledSceneWidth = Math.Max(tableWidth, objectBounds.Right) - objectBounds.Left;
            double unscaledSceneHeight = Math.Max(tableHeight, objectBounds.Bottom) - objectBounds.Top;
            double scale = ResolveWorksheetSceneScale(plan.PageSetup, unscaledSceneWidth, unscaledSceneHeight, availableWidth, availableHeight, worksheetScale);
            sceneY += ExcelPageSetupGeometry.CenteredOffset(plan.PrintOptions?.VerticalCentered, availableHeight, unscaledSceneHeight * scale);
            double clipWidth = Math.Min(availableWidth, unscaledSceneWidth * scale - tileOffsetX);
            double clipHeight = Math.Min(availableHeight, unscaledSceneHeight * scale - tileOffsetY);
            sceneX += plan.PrintOptions?.HorizontalCentered == true
                ? ExcelPageSetupGeometry.CenteredOffset(true, availableWidth, unscaledSceneWidth * scale)
                : plan.RightToLeft ? Math.Max(0D, availableWidth - Math.Min(clipWidth, tileWidth)) : 0D;

            // Continuation pages of an oversized scene show the next page-sized window of it.
            double tableX = sceneX - objectBounds.Left * scale - tileOffsetX;
            double tableY = sceneY - objectBounds.Top * scale - tileOffsetY;
            bool hasCells = plan.HasTable && chunk.RowIndexes.Count > 0 && chunk.ColumnCount > 0;
            SheetExportData? pageData = hasCells ? SelectPageCells(plan, chunk, options) : null;
            WorksheetSceneTextPlan? textPlan = null;
            if (pageData != null) {
                // Without a print area Excel lets text on the last printed column run on to
                // the page edge; an explicit area or a later column page clips it.
                bool lastColumnPage = chunk.StartColumn + chunk.ColumnCount >= plan.ExportData.Values.GetLength(1);
                double pageRight = positioned == null ? pageLeft + availableWidth : sceneX + positioned.Width;
                double virtualRoom = lastColumnPage && !plan.ClipToExportRange
                    ? Math.Max(0D, (pageRight - (tableX + tableWidth * scale)) / Math.Max(0.0001D, scale))
                    : 0D;
                textPlan = CreateWorksheetSceneTextPlan(plan, chunk, pageData, paintColumnWidths, virtualRoom, dateSystem, options);
                if (textPlan.OverflowRight > tableWidth) {
                    clipWidth = Math.Min(pageRight - sceneX, Math.Max(clipWidth, tableX - sceneX + textPlan.OverflowRight * scale));
                }
            }

            clipWidth = Math.Min(clipWidth, tileWidth);
            clipHeight = Math.Min(clipHeight, tileHeight);

            // A continuation page of an oversized drawing does not repeat cells that lie
            // wholly outside its window.
            bool cellsVisible = tableX + Math.Max(tableWidth, textPlan?.OverflowRight ?? 0D) * scale > sceneX + 0.5D &&
                tableX < sceneX + clipWidth - 0.5D &&
                tableY + tableHeight * scale > sceneY + 0.5D &&
                tableY < sceneY + clipHeight - 0.5D;
            Action<PdfCore.PdfPageCanvas>? paintFrame = null;
            if (printGrid != null && !chartsOnly) {
                double windowRight = plan.RightToLeft ? sceneX + clipWidth : Math.Min(pageLeft + availableWidth, sceneX + tileWidth);
                var window = new PrintGridWindow(plan.RightToLeft ? Math.Max(pageLeft, windowRight - tileWidth) : sceneX, sceneY, windowRight, Math.Min(pageBottom, sceneY + tileHeight));
                paintFrame = printGrid.Draw(canvas, plan, chunk, columnWidths, rowHeights, objectBounds, pageData, textPlan, window, tableX, tableY, scale, worksheetScale, defaultFontFamily);
            }
            (double Left, double Top, double Right, double Bottom) edgeRoom = default;
            if (positioned == null) {
                // Borders and outlines are centred on their edges, so the outer half of the outermost ones lies outside the scene.
                // A window that cuts an oversized scene still ends exactly at the page edge.
                double left = tileOffsetX <= 0D ? Math.Min(WorksheetEdgeBorderRoom, sceneX) : 0D;
                double top = tileOffsetY <= 0D ? Math.Min(WorksheetEdgeBorderRoom, sceneY) : 0D;
                double right = unscaledSceneWidth * scale - tileOffsetX <= clipWidth + 0.01D ? WorksheetEdgeBorderRoom : 0D;
                double bottom = unscaledSceneHeight * scale - tileOffsetY <= clipHeight + 0.01D ? WorksheetEdgeBorderRoom : 0D;
                edgeRoom = (left, top, right, bottom);
                canvas.Clip(OfficeLength.Points(sceneX - left), OfficeLength.Points(sceneY - top),
                    OfficeLength.Points(Math.Max(1D, clipWidth) + left + right), OfficeLength.Points(Math.Max(1D, clipHeight) + top + bottom), PaintScene);
            } else {
                // A positioned grid already fits and clips content in its individual cell viewports.
                // Its outer strokes extend beyond the grid's centre-line bounds.
                PaintScene(canvas);
            }
            paintFrame?.Invoke(canvas);

            void PaintScene(PdfCore.PdfPageCanvas target) {
                if (pageData != null && cellsVisible && !chartsOnly) {
                    SheetExportData data = pageData;
                    int[] pageRows = Enumerable.Range(0, chunk.RowIndexes.Count).ToArray();
                    PdfCore.PdfTableStyle tableStyle = CreateWorksheetSceneTableStyle(plan, data, chunk, options, dateSystem, paintColumnWidths, rowHeights, scale);
                    if (positioned != null) tableStyle.ClipTextToCellBounds = true;
                    target.Table(
                        CreatePdfRows(
                            data.Values,
                            data.Styles,
                            data.Hyperlinks,
                            data.CellReferences,
                            data.StructuredTables,
                            data.MergedCells,
                            imagesByCellReference: null,
                            pageRows,
                            0,
                            chunk.ColumnIndexes.Count,
                            options.EmptyCellText,
                            sheetDestinations,
                            cellDestinations,
                            plan.SheetName,
                            defaultFontFamily,
                            scale,
                            preserveWorksheetNoWrap: true,
                            dateSystem: dateSystem,
                            culture: options.Culture,
                            textOverrides: textPlan?.TextOverrides, formattedTexts: textPlan?.FormattedTexts, richText: data.RichText, repeatedCells: plan.RepeatedCells),
                        OfficeLength.Points(tableX),
                        OfficeLength.Points(tableY),
                        OfficeLength.Points(tableWidth * scale),
                        OfficeLength.Points(tableHeight * scale),
                        tableStyle);
                    if (textPlan != null) {
                        AddWorksheetSceneTextOverflows(target, plan, data, textPlan, tableStyle, rowHeights, options,
                            sheetDestinations, cellDestinations, defaultFontFamily, tableX, tableY, scale, dateSystem);
                        AddWorksheetSceneRotatedTexts(target, plan, data, textPlan, tableStyle, paintColumnWidths, rowHeights, options,
                            sheetDestinations, cellDestinations, defaultFontFamily, tableX, tableY, scale, dateSystem);
                    }
                    AddWorksheetSceneConditionalIcons(target, data, paintColumnWidths, rowHeights, tableX, tableY, scale);
                }

                if (positioned != null) return;
                // Objects continued from an earlier page stay below repeated title rows
                // and outside repeated title columns on the sheet's starting edge.
                double titleWidth = chunk.StartColumn > 0 ? GetChunkTitleColumnWidth(chunk, columnWidths) * scale : 0D;
                double objectClipX = titleWidth > 0D && !plan.RightToLeft ? Math.Max(sceneX, tableX + titleWidth) : sceneX - edgeRoom.Left;
                double objectClipRight = titleWidth > 0D && plan.RightToLeft
                    ? Math.Min(sceneX + clipWidth, tableX + tableWidth * scale - titleWidth) : sceneX + clipWidth + edgeRoom.Right;
                double objectClipY = !IsInitialWorksheetRowChunk(plan, chunk) ? Math.Max(sceneY, tableY + GetChunkHeaderRowHeight(chunk, rowHeights) * scale) : sceneY - edgeRoom.Top;
                double objectClipBottom = sceneY + clipHeight + edgeRoom.Bottom;
                target.Clip(OfficeLength.Points(objectClipX), OfficeLength.Points(objectClipY),
                    OfficeLength.Points(Math.Max(1D, objectClipRight - objectClipX)), OfficeLength.Points(Math.Max(1D, objectClipBottom - objectClipY)), objects => {
                        double windowRight = objectClipRight;
                        double windowBottom = objectClipBottom;
                        // Objects wholly outside this page's window are left to the page that shows them.
                        bool Visible(double x, double y, double width, double height) =>
                            x < windowRight && x + width > objectClipX && y < windowBottom && y + height > objectClipY;
                        // Pictures, charts and shapes share one drawing layer, so a panel behind a chart is painted first.
                        var layer = new List<(int Order, int Member, Action Add)>();
                        if (!chartsOnly) foreach (WorksheetImageExportData image in plan.Images)
                            layer.Add((image.Order, 0, () => AddWorksheetSceneImage(objects, plan, image, chunk, columnWidths, rowHeights, tableX, tableY, scale, Visible)));
                        foreach (WorksheetChartExportData chart in plan.Charts)
                            layer.Add((chart.Order, chart.GroupMember, () => AddWorksheetSceneChart(objects, plan, chart, chunk, options, columnWidths, rowHeights, tableX, tableY, scale, Visible)));
                        if (!chartsOnly) foreach (var drawing in plan.DrawingObjects)
                            layer.Add((drawing.Order, drawing.GroupMember, () => AddWorksheetSceneDrawingObject(objects, plan, drawing, chunk, columnWidths, rowHeights, tableX, tableY, scale, Visible)));
                        foreach (var item in layer.OrderBy(item => item.Order).ThenBy(item => item.Member)) item.Add();
                    });
            }
        }

        private static PdfCore.PdfTableStyle CreateWorksheetSceneTableStyle(
            WorksheetPdfExportPlan plan,
            SheetExportData data,
            TableChunk chunk,
            ExcelPdfExportOptions options,
            ExcelDateSystem dateSystem,
            IReadOnlyList<double> columnWidths,
            IReadOnlyList<double> rowHeights,
            double scale) {
            PdfCore.PdfTableStyle style = CreateTableStyle(
                options,
                plan.PageSetup,
                Enumerable.Range(0, chunk.RowIndexes.Count).ToArray(),
                chunk.HeaderRowCount,
                data.Styles,
                data.ConditionalFills,
                data.CellReferences,
                data.StructuredTables,
                data.ColumnWidths,
                data.RowHeights,
                0,
                chunk.ColumnIndexes.Count);
            style.HeaderFill = null;
            style.DiagnosticCellAddress = CreateWorksheetCellAddress(plan.SheetName, data.CellReferences, data.MergedCells);
            ApplyGeneralCellAlignments(style, data.Values, Enumerable.Range(0, chunk.RowIndexes.Count).ToArray());
            style.RightAlignNumeric = false;
            style.HeaderBold = false;
            style.HeaderTextColor = null;
            style.FooterFill = null;
            style.BandedRowFill = null;
            style.BorderColor = null;
            style.ColumnWidths = (columnWidths.Select(width => (double?)width).ToList()) is { } lengths10127 ? System.Linq.Enumerable.ToList(System.Linq.Enumerable.Select(lengths10127, static length => length.HasValue ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(length.Value) : null)) : null;
            style.FixedRowHeights = (rowHeights.Select(height => (double?)height).ToList()) is { } lengths10218 ? System.Linq.Enumerable.ToList(System.Linq.Enumerable.Select(lengths10218, static length => length.HasValue ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(length.Value) : null)) : null;
            style.RowMinHeights = null;
            style.CellPaddingLeft = OfficeLength.Points(WorksheetCellPaddingX * scale);
            style.CellPaddingRight = OfficeLength.Points(WorksheetCellPaddingX * scale);
            style.CellPaddingTop = OfficeLength.Zero;
            style.CellPaddingBottom = OfficeLength.Zero;
            // Excel keeps data bars a little clear of the edges of their cell, whatever its text is indented by.
            foreach (PdfCore.PdfCellDataBar bar in style.CellDataBars?.Values ?? Enumerable.Empty<PdfCore.PdfCellDataBar>()) {
                bar.Margins = (1.3D * scale, 1.5D * scale, 1.3D * scale, 2.3D * scale);
                bar.LineWidth *= scale;
            }
            ApplyWorksheetCellInsets(style, plan.SheetName, data, options, scale);
            if (data.Styles != null) {
                ApplyWorksheetIndents(style, plan, data, options, scale);
                style.CellLinePlacements = CreateCellLinePlacements(plan, data, options, dateSystem, columnWidths, scale);
            }
            style.FontSize = global::OfficeIMO.OfficeLength.Points(GetDefaultTableFontSize(options) * scale);
            style.HeaderFontSize = style.FontSize;
            style.FooterFontSize = style.FontSize;
            style.LineHeight = 1D;
            style.VerticalAlignments = Enumerable.Repeat(global::OfficeIMO.OfficeTextVerticalAlignment.Bottom, chunk.ColumnIndexes.Count).ToList();
            style.MinRowHeight = global::OfficeIMO.OfficeLength.Points(0D);
            style.MaxWidth = null;
            style.PreserveWidth = true;
            style.ShrinkTextToFit = false;
            style.MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(Math.Max(3D, 4D * scale));
            style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
            style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D);
            style.CellIcons = null;
            ApplyWorksheetConditionalIconStyle(style, data, columnWidths, rowHeights, scale);
            style.AltText = "Worksheet " + plan.SheetName;
            return style;
        }

        private static List<double> CreateWorksheetSceneColumnWidths(WorksheetPdfExportPlan plan, TableChunk chunk) {
            var widths = new List<double>(chunk.ColumnIndexes.Count);
            foreach (int column in chunk.ColumnIndexes) {
                widths.Add(GetExportedColumnWidthPoints(plan, column));
            }

            return widths;
        }

        private static List<double> CreateWorksheetSceneRowHeights(WorksheetPdfExportPlan plan, TableChunk chunk) =>
            chunk.RowIndexes.Select(row => GetExportedRowHeightPoints(plan, row)).ToList();

        private static double GetExportedColumnWidthPoints(WorksheetPdfExportPlan plan, int exportedColumn) {
            SheetCellReferences? references = plan.ExportData.CellReferences;
            int rows = references == null ? 0 : Math.Min(plan.ExportedRows, references.RowCount);
            int sourceColumn = references == null ? 0 : GetOriginalColumnNumber(references, exportedColumn, rows);
            if (sourceColumn <= 0) {
                sourceColumn = plan.Geometry.FirstColumn + exportedColumn;
            }

            return GetWorksheetColumnWidthPoints(plan.Geometry, sourceColumn);
        }

        private static double GetExportedRowHeightPoints(WorksheetPdfExportPlan plan, int exportedRow) {
            SheetCellReferences? references = plan.ExportData.CellReferences;
            return GetWorksheetRowHeightPoints(plan.Geometry, references?.SourceRow(exportedRow) ?? plan.Geometry.FirstRow + exportedRow);
        }

        private static double GetWorksheetColumnWidthPoints(WorksheetGeometryData geometry, int sourceColumn, bool printed = true) {
            double width = geometry.DefaultColumnWidth;
            bool hasExplicitWidth = geometry.HasExplicitDefaultColumnWidth;
            for (int index = geometry.Columns.Count - 1; index >= 0; index--) {
                ExcelColumnInfo definition = geometry.Columns[index];
                if (sourceColumn < definition.StartIndex || sourceColumn > definition.EndIndex) {
                    continue;
                }

                if (geometry.RespectHiddenRowsAndColumns && definition.Hidden) {
                    return 0D;
                }

                if (geometry.UseWorksheetColumnWidths &&
                    definition.StoredWidth is double storedWidth &&
                    storedWidth > 0D) {
                    width = storedWidth;
                    hasExplicitWidth = true;
                }
                break;
            }

            if (geometry.PrintScale is { } print && geometry.WorkbookDigitWidthPixels != null) {
                // Excel wraps text for the height of a row in the width the column has on the screen. In a column that prints
                // narrower, that can cut the last line off, so rows are fitted to the printed width there.
                return (printed ? print.Columns : Math.Min(1D, print.Columns)) * 0.75D * Utilities.ExcelColumnGeometry.GetWidthPixels(
                    hasExplicitWidth ? width : null, null, (uint)geometry.BaseColumnWidth, geometry.WorkbookDigitWidthPixels.Value);
            }

            if ((geometry.MaximumDigitWidthPoints ?? geometry.KnownDigitWidthPoints) is double maximumDigitWidth) {
                if (!hasExplicitWidth) {
                    // baseColWidth excludes the margin and gridline allowance.
                    // The five logical pixels are format padding at 96 DPI.
                    const double paddingPoints = 5D * 72D / 96D;
                    return Math.Max(0.75D, geometry.BaseColumnWidth * maximumDigitWidth + paddingPoints);
                }
                // The stored width already includes the character-unit padding.
                // Keep PDF geometry in points rather than quantizing it to a screen
                // pixel grid. Printer-specific hinting remains a separate limit.
                return Math.Max(0.75D, width * maximumDigitWidth);
            }

            // The width Excel gives the column, which drawings are placed by as well.
            if (geometry.WorkbookDigitWidthPixels != null)
                return Utilities.ExcelColumnGeometry.GetWidthPixels(hasExplicitWidth ? width : null, null, (uint)geometry.BaseColumnWidth, geometry.WorkbookDigitWidthPixels.Value) * 72D / 96D;

            // Preserve the established estimate when the workbook default font
            // program is unavailable; a substituted text font does not establish
            // the workbook's column units.
            const double fallbackDigitWidth = 7D;
            double pixels = Math.Truncate((256D * width + Math.Truncate(128D / fallbackDigitWidth)) / 256D * fallbackDigitWidth) + 5D;
            return Math.Max(0.75D, Math.Max(1D, pixels) * 72D / 96D);
        }

        private static double GetWorksheetRowHeightPoints(WorksheetGeometryData geometry, int sourceRow) {
            return geometry.RowsByIndex.TryGetValue(sourceRow, out ExcelRowInfo? definition)
                ? GetWorksheetDefinedRowHeightPoints(geometry, definition)
                : geometry.HidesUndefinedRows ? 0D : GetWorksheetAutomaticRowHeightPoints(geometry, sourceRow);
        }

        private static double[] GetExportedRowHeightPrefix(WorksheetPdfExportPlan plan) {
            if (plan.RowHeightPrefix != null) return plan.RowHeightPrefix;
            int sourceRows = plan.ExportData.Values.GetLength(0);
            var prefix = new double[sourceRows + 1];
            for (int row = 0; row < sourceRows; row++)
                prefix[row + 1] = prefix[row] + GetExportedRowHeightPoints(plan, row);
            return plan.RowHeightPrefix = prefix;
        }

        private static double[] GetExportedColumnWidthPrefix(WorksheetPdfExportPlan plan) {
            if (plan.ColumnWidthPrefix != null) return plan.ColumnWidthPrefix;
            int count = plan.ExportData.Values.GetLength(1);
            var prefix = new double[count + 1];
            for (int column = 0; column < count; column++)
                prefix[column + 1] = prefix[column] + GetExportedColumnWidthPoints(plan, column);
            return plan.ColumnWidthPrefix = prefix;
        }

        private static double GetWorksheetAutomaticRowHeightPoints(WorksheetGeometryData geometry, int sourceRow) =>
            (geometry.AutomaticRowHeight?.Invoke(sourceRow) is double height && height > 0D ? height : geometry.DefaultRowHeight) * (geometry.PrintScale?.Rows ?? 1D);

        // Stored heights apply even without customHeight; that flag only prevents native refitting.
        private static double GetWorksheetDefinedRowHeightPoints(WorksheetGeometryData geometry, ExcelRowInfo definition) =>
            geometry.RespectHiddenRowsAndColumns && definition.Hidden ? 0D
                : geometry.UseWorksheetRowHeights &&
                  definition.StoredHeight is double storedHeight && storedHeight > 0D
                    ? storedHeight * (geometry.PrintScale?.Rows ?? 1D) : GetWorksheetAutomaticRowHeightPoints(geometry, definition.Index);

        private static double GetWorksheetRowHeightRangePoints(WorksheetGeometryData geometry, int firstRow, int endRow) {
            if (endRow <= firstRow) return 0D;
            double printScale = geometry.PrintScale?.Rows ?? 1D;
            double undefinedHeight = geometry.HidesUndefinedRows ? 0D : geometry.DefaultRowHeight * printScale;
            double total = (endRow - firstRow) * undefinedHeight;
            var seen = new HashSet<int>();
            for (int index = geometry.Rows.Count - 1; index >= 0; index--) {
                ExcelRowInfo definition = geometry.Rows[index];
                if (definition.Index < firstRow || definition.Index >= endRow || !seen.Add(definition.Index)) continue;
                total += GetWorksheetDefinedRowHeightPoints(geometry, definition) - undefinedHeight;
            }
            if (geometry.AutomaticRowHeight is { } automatic && !geometry.HidesUndefinedRows) {
                for (int row = firstRow; row < endRow; row++) {
                    if (automatic(row) is double height && height > 0D && !geometry.RowsByIndex.ContainsKey(row)) total += (height - geometry.DefaultRowHeight) * printScale;
                }
            }
            return total;
        }

        private static double ResolveWorksheetSceneScale(
            ExcelSheetPageSetup? pageSetup,
            double sceneWidth,
            double sceneHeight,
            double availableWidth,
            double availableHeight,
            double worksheetScale) {
            // Excel prints at the page setup's scale (100 % by default) and shrinks only when
            // the page setup asks to fit. Content larger than a page continues on further
            // pages instead of being shrunk silently.
            double scale = worksheetScale;
            if (IsFitToWidth(pageSetup) && sceneWidth * scale > availableWidth) {
                scale = Math.Min(scale, availableWidth / Math.Max(1D, sceneWidth));
            }

            if (IsFitToHeight(pageSetup) && sceneHeight * scale > availableHeight) {
                scale = Math.Min(scale, availableHeight / Math.Max(1D, sceneHeight));
            }

            // A lower bound here can push retained cells outside the page when media
            // precedes a distant used range. Both computed ratios are already positive.
            return scale;
        }

        private static double GetWorksheetAuthoredScale(ExcelSheetPageSetup? pageSetup) {
            if (!ExcelPageSetupGeometry.HasFitToPageScale(pageSetup) &&
                pageSetup?.Scale is uint scale &&
                scale > 0U) {
                return Math.Max(0.1D, Math.Min(4D, scale / 100D));
            }

            return 1D;
        }

        private static bool IsFitToWidth(ExcelSheetPageSetup? pageSetup) =>
            ExcelPageSetupGeometry.HasFitToPageScale(pageSetup) &&
            pageSetup?.FitToWidth is uint fitToWidth &&
            fitToWidth > 0U;

        private static WorksheetSceneBounds MeasureWorksheetObjects(
            WorksheetPdfExportPlan plan,
            TableChunk chunk,
            IReadOnlyList<double> columnWidths,
            IReadOnlyList<double> rowHeights) {
            double left = 0D;
            double top = 0D;
            double right = 0D;
            double bottom = 0D;
            foreach (WorksheetImageExportData image in plan.Images) {
                var bounds = WorksheetImageBounds(image);
                if (!TryGetWorksheetMediaOffset(plan, chunk, columnWidths, rowHeights, image.RowIndex, image.ColumnIndex,
                        image.Absolute, image.OffsetXPoints, image.OffsetYPoints, bounds, out double x, out double y)) {
                    continue;
                }

                left = Math.Min(left, x + bounds.Left);
                top = Math.Min(top, y + bounds.Top);
                right = Math.Max(right, x + bounds.Right);
                bottom = Math.Max(bottom, y + bounds.Bottom);
            }

            foreach (WorksheetChartExportData chart in plan.Charts) {
                ExcelChartInfo snapshot = chart.Snapshot;
                if (!TryGetWorksheetChartOffset(plan, chunk, columnWidths, rowHeights, snapshot, out double x, out double y)) {
                    continue;
                }

                left = Math.Min(left, x + snapshot.OffsetX.ToPoints());
                top = Math.Min(top, y + snapshot.OffsetY.ToPoints());
                right = Math.Max(right, x + (snapshot.OffsetX + snapshot.Width).ToPoints());
                bottom = Math.Max(bottom, y + (snapshot.OffsetY + snapshot.Height).ToPoints());
            }

            foreach (var drawing in plan.DrawingObjects) {
                (double width, double height) = GetWorksheetDrawingSize(plan, drawing);
                if (!TryGetWorksheetDrawingOffset(plan, chunk, columnWidths, rowHeights, drawing,
                        width, height, out double x, out double y)) continue;
                var bounds = DrawingBounds(drawing, x + plan.Geometry.PrintedWidth(drawing.OffsetXPixels), y + plan.Geometry.PrintedHeight(drawing.OffsetYPixels), width, height);
                left = Math.Min(left, bounds.Left);
                top = Math.Min(top, bounds.Top);
                right = Math.Max(right, bounds.Right);
                bottom = Math.Max(bottom, bounds.Bottom);
            }
            // Only the last page of each axis grows for objects; on earlier pages the rest
            // of an object continues on the page that holds the following rows or columns.
            double tableRight = columnWidths.Sum();
            double tableBottom = rowHeights.Sum();
            if (plan.HasTable && !IsLastWorksheetColumnChunk(plan, chunk)) right = Math.Min(right, tableRight);
            if (plan.HasTable && !IsLastWorksheetRowChunk(plan, chunk)) bottom = Math.Min(bottom, tableBottom);
            if (chunk.StartColumn > 0) left = 0D;
            if (!IsInitialWorksheetRowChunk(plan, chunk)) top = 0D;
            if (plan.RightToLeft) {
                double width = Math.Max(1D, tableRight);
                return new WorksheetSceneBounds(width - Math.Max(width, right), top, width - left, bottom);
            }
            return new WorksheetSceneBounds(left, top, right, bottom);
        }

        private static void AddWorksheetSceneImage(
            PdfCore.PdfPageCanvas canvas,
            WorksheetPdfExportPlan plan,
            WorksheetImageExportData image,
            TableChunk chunk,
            IReadOnlyList<double> columnWidths,
            IReadOnlyList<double> rowHeights,
            double sceneX,
            double sceneY,
            double scale,
            Func<double, double, double, double, bool>? visible = null) {
            double tableWidth = Math.Max(1D, columnWidths.Sum());
            var bounds = WorksheetImageBounds(image);
            if (!TryGetWorksheetMediaOffset(plan, chunk, columnWidths, rowHeights, image.RowIndex, image.ColumnIndex,
                    image.Absolute, image.OffsetXPoints, image.OffsetYPoints, bounds, out double x, out double y)) {
                return;
            }

            double imageX = GetWorksheetSceneObjectX(plan, tableWidth, x + image.OffsetXPoints, image.WidthPoints);
            if (visible != null && !visible(sceneX + (imageX + bounds.Left - image.OffsetXPoints) * scale,
                    sceneY + (y + bounds.Top) * scale, (bounds.Right - bounds.Left) * scale, (bounds.Bottom - bounds.Top) * scale)) {
                return;
            }

            // Rotation and flips go to the canvas placement; the style carries only the source crop.
            PdfCore.PdfImageStyle style = CreateConverterImageStyle();
            style.Crop = image.SourceCrop ?? global::OfficeIMO.OfficeImageSourceCrop.None;
            canvas.Image(
                image.Bytes,
                global::OfficeIMO.OfficeLength.Points(sceneX + imageX * scale),
                global::OfficeIMO.OfficeLength.Points(sceneY + (y + image.OffsetYPoints) * scale),
                global::OfficeIMO.OfficeLength.Points(image.WidthPoints * scale),
                global::OfficeIMO.OfficeLength.Points(image.HeightPoints * scale),
                style,
                linkUri: image.LinkUri,
                linkContents: image.LinkUri != null ? image.AlternativeText : null,
                altText: image.AlternativeText,
                rotation: -image.RotationDegrees,
                horizontalFlip: image.HorizontalFlip,
                verticalFlip: image.VerticalFlip);
        }

        private static void AddWorksheetSceneChart(
            PdfCore.PdfPageCanvas canvas,
            WorksheetPdfExportPlan plan,
            WorksheetChartExportData chart,
            TableChunk chunk,
            ExcelPdfExportOptions options,
            IReadOnlyList<double> columnWidths,
            IReadOnlyList<double> rowHeights,
            double sceneX,
            double sceneY,
            double scale,
            Func<double, double, double, double, bool>? visible = null) {
            double tableWidth = Math.Max(1D, columnWidths.Sum());
            ExcelChartInfo snapshot = chart.Snapshot;
            if (!TryGetWorksheetChartOffset(plan, chunk, columnWidths, rowHeights, snapshot, out double x, out double y)) {
                return;
            }

            double chartX = GetWorksheetSceneObjectX(plan, tableWidth, x + snapshot.OffsetX.ToPoints(), snapshot.Width.ToPoints());
            if (visible != null && !visible(sceneX + chartX * scale, sceneY + (y + snapshot.OffsetY.ToPoints()) * scale,
                    snapshot.Width.ToPoints() * scale, snapshot.Height.ToPoints() * scale)) {
                return;
            }

            // A chart that continues across pages is reported once, and rendered once while its pages follow each other.
            if (!plan.ChartRenderings.TryGetValue(chart, out OfficeDrawing? rendering)) {
                rendering = RenderChart(options, plan.SheetName, snapshot,
                    CreateOfficeChartSnapshotCore(snapshot, options, preserveWorksheetLegend: true), report: plan.ReportedCharts.Add(chart));
                if (plan.ChartRenderings.Count >= MaximumKeptChartRenderings) plan.ChartRenderings.Clear();
                plan.ChartRenderings[chart] = rendering;
            }

            string chartName = string.IsNullOrWhiteSpace(snapshot.Title) ? snapshot.Name : snapshot.Title!;
            canvas.Drawing(
                rendering,
                global::OfficeIMO.OfficeLength.Points(sceneX + chartX * scale),
                global::OfficeIMO.OfficeLength.Points(sceneY + (y + snapshot.OffsetY.ToPoints()) * scale),
                global::OfficeIMO.OfficeLength.Points(snapshot.Width.ToPoints() * scale),
                global::OfficeIMO.OfficeLength.Points(snapshot.Height.ToPoints() * scale),
                new PdfCore.PdfDrawingStyle {
                    AltText = string.IsNullOrWhiteSpace(chartName) ? "Worksheet chart" : chartName
                });
        }

        private static bool TryGetWorksheetChartOffset(WorksheetPdfExportPlan plan, TableChunk chunk,
            IReadOnlyList<double> columnWidths, IReadOnlyList<double> rowHeights, ExcelChartInfo snapshot, out double x, out double y) {
            double left = snapshot.OffsetX.ToPoints(), top = snapshot.OffsetY.ToPoints();
            if (snapshot.Absolute is not { } place)
                return TryGetWorksheetObjectOffset(plan, chunk, columnWidths, rowHeights, snapshot.RowIndex, snapshot.ColumnIndex, out x, out y,
                    left + snapshot.Width.ToPoints(), top + snapshot.Height.ToPoints(), left, top);
            return TryGetWorksheetMediaOffset(plan, chunk, columnWidths, rowHeights, snapshot.RowIndex, snapshot.ColumnIndex,
                (PixelsToPoints(place.X), PixelsToPoints(place.Y)), left, top,
                (left, top, left + snapshot.Width.ToPoints(), top + snapshot.Height.ToPoints()), out x, out y);
        }

        // Print-area filtering chose the cell of an absolute picture before fonts were measured. Keep that cell, so
        // the picture stays in the layout, and measure its position from the cell's final place.
        private static bool TryGetWorksheetMediaOffset(WorksheetPdfExportPlan plan, TableChunk chunk,
            IReadOnlyList<double> columnWidths, IReadOnlyList<double> rowHeights, int row, int column,
            (double X, double Y)? absolute, double offsetX, double offsetY,
            (double Left, double Top, double Right, double Bottom) bounds, out double x, out double y) {
            double dx = 0D, dy = 0D;
            if (absolute is { } origin) {
                (double left, double top) = plan.Geometry.AbsoluteOffset(plan.Geometry.PrintedWidth(origin.X / 0.75D), plan.Geometry.PrintedHeight(origin.Y / 0.75D), row, column);
                dx = left - offsetX;
                dy = top - offsetY;
            }
            if (!TryGetWorksheetObjectOffset(plan, chunk, columnWidths, rowHeights, row, column, out x, out y,
                bounds.Right + dx, bounds.Bottom + dy, bounds.Left + dx, bounds.Top + dy)) return false;
            x += dx;
            y += dy;
            return true;
        }

        private static bool TryGetWorksheetObjectOffset(
            WorksheetPdfExportPlan plan,
            TableChunk chunk,
            IReadOnlyList<double> columnWidths,
            IReadOnlyList<double> rowHeights,
            int sourceRow,
            int sourceColumn,
            out double x,
            out double y,
            double objectRight = 0D,
            double objectBottom = 0D,
            double objectLeft = 0D,
            double objectTop = 0D) {
            x = 0D;
            y = 0D;
            SheetCellReferences? references = plan.ExportData.CellReferences;
            if (references == null || chunk.RowIndexes.Count == 0 || chunk.ColumnCount <= 0) {
                if (plan.HasTable ||
                    sourceRow < plan.Geometry.FirstRow ||
                    sourceColumn < plan.Geometry.FirstColumn) {
                    return false;
                }

                y += GetWorksheetRowHeightRangePoints(plan.Geometry, plan.Geometry.FirstRow, sourceRow);
                for (int column = plan.Geometry.FirstColumn; column < sourceColumn; column++) {
                    x += GetWorksheetColumnWidthPoints(plan.Geometry, column);
                }
                return true;
            }

            int[] sourceRows = chunk.GetSourceRows(references);
            int localRow = Array.IndexOf(sourceRows, sourceRow);

            if (localRow >= 0 &&
                chunk.RowIndexes[localRow] < plan.ExportData.HeaderRowCount &&
                !IsInitialWorksheetRowChunk(plan, chunk)) {
                return false;
            }

            if (localRow < 0 && TryGetEarlierRowBandOffset(plan, chunk, references, rowHeights, sourceRow, objectBottom, out double bandY)) {
                // An object anchored on an earlier page continues into this page's rows.
                y = bandY;
            } else if (localRow < 0 && objectTop < 0D && !IsLastWorksheetRowChunk(plan, chunk) &&
                sourceRow > sourceRows[sourceRows.Length - 1]) {
                // A rotated frame can reach back from a later band. Position the
                // original anchor beyond this band and let its clip cut the drawing.
                int lastRow = sourceRows[sourceRows.Length - 1];
                if (lastRow <= 0) return false;
                double gap = GetWorksheetRowHeightRangePoints(plan.Geometry, lastRow + 1, sourceRow);
                if (gap + objectTop >= -0.01D) return false;
                y = rowHeights.Sum() + gap;
            } else if (localRow < 0) {
                if (plan.ClipToExportRange) {
                    return false;
                }

                int lastExportedRow = Math.Min(plan.ExportedRows, references.RowCount) - 1;
                int lastSourceRow = GetLastOriginalRowNumber(references, lastExportedRow);
                if (sourceRow < plan.Geometry.FirstRow && IsInitialWorksheetRowChunk(plan, chunk)) {
                    // Virtual leading space belongs to canvas geometry, not a dense cell range.
                    y -= GetWorksheetRowHeightRangePoints(plan.Geometry, sourceRow, plan.Geometry.FirstRow);
                } else {
                    if (lastSourceRow <= 0 || sourceRow <= lastSourceRow || !chunk.RowIndexes.Contains(lastExportedRow)) return false;
                    for (int index = 0; index < rowHeights.Count; index++) y += rowHeights[index];
                    y += GetWorksheetRowHeightRangePoints(plan.Geometry, lastSourceRow + 1, sourceRow);
                }
            } else {
                for (int index = 0; index < localRow; index++) {
                    y += rowHeights[index];
                }
            }

            int localColumn = Array.IndexOf(chunk.GetSourceColumns(references, Math.Min(plan.ExportedRows, references.RowCount)), sourceColumn);

            if (localColumn >= 0) {
                for (int index = 0; index < localColumn; index++) {
                    x += columnWidths[index];
                }
                return true;
            }

            if (TryGetEarlierColumnBandOffset(plan, chunk, references, columnWidths, sourceColumn, objectRight, out double bandX)) {
                x = bandX;
                return true;
            }

            if (!plan.ClipToExportRange && sourceColumn < plan.Geometry.FirstColumn && chunk.StartColumn == 0) {
                for (int column = sourceColumn; column < plan.Geometry.FirstColumn; column++)
                    x -= GetWorksheetColumnWidthPoints(plan.Geometry, column);
                return true;
            }

            if (objectLeft < 0D && !IsLastWorksheetColumnChunk(plan, chunk)) {
                int lastColumn = GetOriginalColumnNumber(references, chunk.StartColumn + chunk.ColumnCount - 1,
                    Math.Min(plan.ExportedRows, references.RowCount));
                if (lastColumn <= 0 || sourceColumn <= lastColumn) return false;
                double gap = 0D;
                for (int column = lastColumn + 1; column < sourceColumn; column++) {
                    gap += GetWorksheetColumnWidthPoints(plan.Geometry, column);
                    if (gap + objectLeft >= -0.01D) return false;
                }
                x = columnWidths.Sum() + gap;
                return true;
            }

            int lastExportedColumn = references.ColumnCount - 1;
            int lastSourceColumn = GetLastOriginalColumnNumber(
                references,
                lastExportedColumn,
                Math.Min(plan.ExportedRows, references.RowCount));
            if (plan.ClipToExportRange ||
                lastSourceColumn <= 0 ||
                sourceColumn <= lastSourceColumn ||
                chunk.StartColumn + chunk.ColumnCount - 1 != lastExportedColumn) {
                return false;
            }

            // A final page can display repeated titles followed by a distant body segment.
            // Omitted source columns do not occupy space on that page; only the genuine
            // trailing gap beyond the last exported column contributes additional width.
            x = columnWidths.Sum();
            for (int column = lastSourceColumn + 1; column < sourceColumn; column++) {
                x += GetWorksheetColumnWidthPoints(plan.Geometry, column);
            }

            return true;
        }

        /// <summary>
        /// Excel prints the sheet at its own scale and splits a drawing that crosses a page
        /// break; the part below the break appears at the top of the next page's rows.
        /// </summary>
        private static bool TryGetEarlierRowBandOffset(
            WorksheetPdfExportPlan plan,
            TableChunk chunk,
            SheetCellReferences references,
            IReadOnlyList<double> rowHeights,
            int sourceRow,
            double objectBottom,
            out double y) {
            y = 0D;
            if (IsInitialWorksheetRowChunk(plan, chunk) || chunk.HeaderRowCount >= chunk.RowIndexes.Count) return false;
            int firstBodySourceRow = chunk.GetSourceRows(references)[chunk.HeaderRowCount];
            if (firstBodySourceRow <= 0 || sourceRow >= firstBodySourceRow || sourceRow < plan.Geometry.FirstRow) return false;
            double headerHeight = 0D;
            for (int index = 0; index < chunk.HeaderRowCount; index++) headerHeight += rowHeights[index];
            double distance = 0D;
            // Heights only add up, so an object that ends before this page is known after the first rows below it.
            for (int row = sourceRow; row < firstBodySourceRow; row++) {
                distance += GetWorksheetRowHeightPoints(plan.Geometry, row);
                if (distance > objectBottom) return false;
            }
            y = headerHeight - distance;
            return y + objectBottom > headerHeight + 0.01D;
        }

        private static bool TryGetEarlierColumnBandOffset(
            WorksheetPdfExportPlan plan,
            TableChunk chunk,
            SheetCellReferences references,
            IReadOnlyList<double> columnWidths,
            int sourceColumn,
            double objectRight,
            out double x) {
            x = 0D;
            if (chunk.StartColumn <= 0 || chunk.ColumnCount <= 0) return false;
            int rows = Math.Min(plan.ExportedRows, references.RowCount);
            int firstBodySourceColumn = GetOriginalColumnNumber(references, chunk.StartColumn, rows);
            if (firstBodySourceColumn <= 0 || sourceColumn >= firstBodySourceColumn || sourceColumn < plan.Geometry.FirstColumn) return false;
            double titleWidth = GetChunkTitleColumnWidth(chunk, columnWidths);
            double distance = 0D;
            for (int column = sourceColumn; column < firstBodySourceColumn; column++) distance += GetWorksheetColumnWidthPoints(plan.Geometry, column);
            x = titleWidth - distance;
            return x + objectRight > titleWidth + 0.01D;
        }

        private static double GetChunkTitleColumnWidth(TableChunk chunk, IReadOnlyList<double> columnWidths) {
            double width = 0D;
            for (int index = 0; index < chunk.ColumnIndexes.Count && index < columnWidths.Count; index++) {
                if (chunk.ColumnIndexes[index] < chunk.StartColumn) width += columnWidths[index];
            }

            return width;
        }

        private static double GetChunkHeaderRowHeight(TableChunk chunk, IReadOnlyList<double> rowHeights) {
            double height = 0D;
            for (int index = 0; index < chunk.HeaderRowCount && index < rowHeights.Count; index++) height += rowHeights[index];
            return height;
        }

        private static bool IsLastWorksheetRowChunk(WorksheetPdfExportPlan plan, TableChunk chunk) =>
            !plan.HasTable || chunk.RowIndexes.Count == 0 || chunk.RowIndexes.Contains(plan.ExportedRows - 1);

        private static bool IsLastWorksheetColumnChunk(WorksheetPdfExportPlan plan, TableChunk chunk) =>
            !plan.HasTable || chunk.ColumnCount == 0 || chunk.StartColumn + chunk.ColumnCount >= plan.ExportData.Values.GetLength(1);

        private static bool IsInitialWorksheetRowChunk(WorksheetPdfExportPlan plan, TableChunk chunk) {
            int headerRows = Math.Min(plan.ExportData.HeaderRowCount, plan.ExportedRows);
            return plan.ExportedRows <= headerRows || chunk.RowIndexes.Contains(headerRows);
        }

        private static int GetLastOriginalRowNumber(SheetCellReferences references, int startRow) {
            int row = Math.Min(startRow, references.RowCount - 1);
            return row >= 0 ? references.SourceRow(row) : 0;
        }

        private static int GetLastOriginalColumnNumber(SheetCellReferences references, int startColumn, int rows) {
            int column = Math.Min(startColumn, references.ColumnCount - 1);
            return column >= 0 ? GetOriginalColumnNumber(references, column, rows) : 0;
        }

        private readonly struct WorksheetSceneBounds {
            public WorksheetSceneBounds(double left, double top, double right, double bottom) {
                Left = left;
                Top = top;
                Right = right;
                Bottom = bottom;
            }

            public double Left { get; }
            public double Top { get; }
            public double Right { get; }
            public double Bottom { get; }
        }
    }
}
