using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Utilities;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static IReadOnlyList<ExcelWorksheetDrawingObjectInfo> ReadWorksheetDrawingObjects(
            ExcelSheet? sheet, ExcelPdfExportOptions options, string sheetName,
            WorksheetDrawingFilter filter, ExcelSourceImageBudget budget, WorksheetGeometryData geometry,
            Lazy<ExcelWorksheetGeometryIndex>? cellSizes) {
            if (sheet == null || !options.Uses(ExcelPdfWorksheetFeatures.Images)) return Array.Empty<ExcelWorksheetDrawingObjectInfo>();
            var result = new List<ExcelWorksheetDrawingObjectInfo>();
            foreach (var drawing in ExcelWorksheetDrawingObjectResolver.FindDrawingObjects(sheet, leavesOutHidden: filter.HiddenCells != null,
                drawsSmartArt: DrawsWorksheetSmartArt(options),
                automaticRowHeight: row => cellSizes?.Value.AutomaticRowHeight?.Invoke(row) ?? 0D)) {
                options.CancellationToken.ThrowIfCancellationRequested();
                if (drawing.HiddenAt.HasValue) {
                    filter.HiddenDrawings++;
                    continue;
                }
                if (drawing.Absolute is { } position) {
                    var anchor = geometry.AbsoluteOrigin(PixelsToPoints(position.X), PixelsToPoints(position.Y));
                    drawing.Row = anchor.Row;
                    drawing.Column = anchor.Column;
                }
                // A turned shape belongs to the cell its outline is anchored to, even when its frame starts elsewhere.
                (int anchorRow, int anchorColumn) = drawing.CellOutline is { Row: > 0, Column: > 0 } outline
                    ? (outline.Row, outline.Column) : (drawing.Row, drawing.Column);
                if (!filter.Exports(anchorRow, anchorColumn)) continue;
                if ((drawing.ToColumn is int toColumn && !ExcelImageExportLimits.IsValidMarkerSpan(drawing.Column - 1, toColumn - 1, 16384))
                    || (drawing.ToRow is int toRow && !ExcelImageExportLimits.IsValidMarkerSpan(drawing.Row - 1, toRow - 1, 1048576))) {
                    AddWarning(options, sheetName, "WorksheetDrawingObject",
                        $"Worksheet drawing '{drawing.Name}' was not exported: its anchor exceeds the supported span.",
                        OfficeConversionLossKind.Omission);
                    continue;
                }
                if (!drawing.IsRenderable || options.WorksheetLayout != ExcelPdfWorksheetLayoutMode.WorksheetCanvas) {
                    AddWarning(options, sheetName, "worksheet-drawing-object",
                        $"Worksheet drawing '{drawing.Name}' was not exported: {drawing.UnsupportedReason ?? "drawing shapes require worksheet-canvas layout"}.",
                        OfficeConversionLossKind.Omission);
                    continue;
                }
                if (!drawing.TryLoadPicture(budget, options.CancellationToken, out string? reason,
                    PdfCore.PdfDocument.TryPrepareImageKeepingSvg)) {
                    AddWarning(options, sheetName, "worksheet-drawing-object",
                        $"Worksheet drawing '{drawing.Name}' was not exported: {reason ?? "source-image budget exceeded or picture data missing"}",
                        OfficeConversionLossKind.Omission);
                    continue;
                }
                foreach (string omission in drawing.SmartArt?.Omissions ?? Array.Empty<string>()) {
                    AddWarning(options, sheetName, "worksheet-smart-art",
                        $"Part of worksheet SmartArt diagram '{drawing.Name}' was not exported: {omission}.", OfficeConversionLossKind.Omission);
                }
                result.Add(drawing);
            }
            return result;
        }

        /// <summary>
        /// Drawings are read before the fonts of the PDF are known, over rows fitted with the installed fonts. Places them over
        /// the rows of the PDF, which can be higher or lower.
        /// </summary>
        private static void PlaceDrawingsOverFittedRows(IReadOnlyList<WorksheetPdfExportPlan> plans, ExcelPdfExportOptions options) {
            if (!FitsRowsToText(options)) return;
            foreach (WorksheetPdfExportPlan plan in plans) {
                if (plan.Sheet is not { } sheet || plan.DrawingFilter is not { } filter || plan.Images.Count + plan.Charts.Count + plan.DrawingObjects.Count == 0) continue;
                options.CancellationToken.ThrowIfCancellationRequested();
                ExcelWorksheetGeometryIndex cellSizes = ExcelPartRef.Worksheet(sheet).CreateWorksheetGeometry();
                cellSizes.AutomaticRowHeight = plan.Geometry.AutomaticRowHeight;
                bool leavesOutHidden = filter.HiddenCells != null;
                foreach (WorksheetImageExportData image in plan.Images) {
                    if (image.Source is not { HasAbsoluteAnchor: false } source) continue;
                    var place = MeasureImage(source, leavesOutHidden ? cellSizes : null, filter.DefaultRowsHidden, cellSizes);
                    if (place.Cells.IsHidden) continue;
                    (image.WidthPoints, image.HeightPoints, image.OffsetXPoints, image.OffsetYPoints) = (place.Width.ToPoints(), place.Height.ToPoints(), place.X, place.Y);
                }
                foreach (WorksheetChartExportData chart in plan.Charts) {
                    if (chart.Source != null && chart.Snapshot.Absolute == null)
                        chart.Snapshot = chart.Source.PlaceOver(cellSizes, leavesOutHidden, filter.DefaultRowsHidden, chart.Snapshot);
                }
                // The others end in a cell, which their size follows when they are drawn.
                if (!plan.DrawingObjects.Any(static drawing => drawing.Absolute == null && (drawing.GroupMember > 0 || drawing.CellOutline.HasValue))) continue;
                var places = new Dictionary<(int Order, int GroupMember), ExcelWorksheetDrawingObjectInfo>();
                foreach (ExcelWorksheetDrawingObjectInfo place in ExcelWorksheetDrawingObjectResolver.FindDrawingObjects(sheet, leavesOutHidden,
                    DrawsWorksheetSmartArt(options), automaticRowHeight: plan.Geometry.AutomaticRowHeight)) {
                    if (place.GroupMember > 0 || place.CellOutline.HasValue) places[(place.Order, place.GroupMember)] = place;
                }
                foreach (ExcelWorksheetDrawingObjectInfo drawing in plan.DrawingObjects) {
                    if (drawing.Absolute == null && places.TryGetValue((drawing.Order, drawing.GroupMember), out ExcelWorksheetDrawingObjectInfo? place)) drawing.MoveTo(place);
                }
            }
        }

        /// <summary>
        /// Moves pictures and charts with the cells under them, which Excel prints in another size than it shows them. Those that
        /// start and end in a cell are stretched as well, also when they don't size with their cells on the sheet. Those with one
        /// cell for an anchor are printed in their own size.
        /// </summary>
        private static void StretchDrawings(IReadOnlyList<WorksheetPdfExportPlan> plans) {
            var stretched = new HashSet<WorksheetChartExportData>();
            foreach (WorksheetPdfExportPlan plan in plans) {
                if (plan.Geometry.PrintScale is not { } scale) continue;
                foreach (WorksheetImageExportData image in plan.Images) {
                    // A picture on its side covers cells as wide as it is high, around the centre it has upright.
                    bool turned = image.Source?.IsQuarterTurned == true;
                    double left = image.OffsetXPoints + (turned ? (image.WidthPoints - image.HeightPoints) / 2D : 0D);
                    double top = image.OffsetYPoints + (turned ? (image.HeightPoints - image.WidthPoints) / 2D : 0D);
                    if (image.Source?.HasTwoCellAnchor == true) {
                        image.WidthPoints *= turned ? scale.Rows : scale.Columns;
                        image.HeightPoints *= turned ? scale.Columns : scale.Rows;
                    }
                    image.OffsetXPoints = left * scale.Columns - (turned ? (image.WidthPoints - image.HeightPoints) / 2D : 0D);
                    image.OffsetYPoints = top * scale.Rows - (turned ? (image.HeightPoints - image.WidthPoints) / 2D : 0D);
                }
                // Print areas that overlap share their charts.
                foreach (WorksheetChartExportData chart in plan.Charts.Where(stretched.Add)) {
                    (double X, double Y) group = chart.Snapshot.GroupAnchor is { Row: > 0, Column: > 0 } anchor
                        ? GetCellDistance(plan.Geometry, chart.Snapshot.RowIndex, chart.Snapshot.ColumnIndex, anchor.Row, anchor.Column) : default;
                    chart.Snapshot = chart.Snapshot.Print(scale.Columns, scale.Rows, chart.GroupMember > 0 || chart.Source?.HasTwoCellAnchor == true, group);
                }
            }
        }

        private static void MeasureObjectPictures(IReadOnlyList<WorksheetPdfExportPlan> plans) {
            foreach (WorksheetPdfExportPlan plan in plans) {
                foreach (WorksheetImageExportData image in plan.Images) {
                    if (image.ObjectCells is not { ToRow: int toRow, ToColumn: int toColumn } cells) continue;
                    image.WidthPoints = Math.Max(0.75D, plan.Geometry.PrintedWidth((cells.ToOffsetX - cells.OffsetX).ToPoints() / 0.75D)
                        + GetWorksheetColumnWidthRangePoints(plan.Geometry, cells.Column, toColumn));
                    image.HeightPoints = Math.Max(0.75D, plan.Geometry.PrintedHeight((cells.ToOffsetY - cells.OffsetY).ToPoints() / 0.75D)
                        + GetWorksheetRowHeightRangePoints(plan.Geometry, cells.Row, toRow));
                }
            }
        }

        private static double GetWorksheetColumnWidthRangePoints(WorksheetGeometryData geometry, int firstColumn, int endColumn) {
            double total = 0D;
            for (int column = firstColumn; column < endColumn; column++) total += GetWorksheetColumnWidthPoints(geometry, column);
            return total;
        }

        /// <summary>How far the corner of a cell lies from that of another, in points. Negative to the left and above.</summary>
        private static (double X, double Y) GetCellDistance(WorksheetGeometryData geometry, int fromRow, int fromColumn, int row, int column) =>
            (GetWorksheetColumnWidthRangePoints(geometry, fromColumn, column) - GetWorksheetColumnWidthRangePoints(geometry, column, fromColumn),
                GetWorksheetRowHeightRangePoints(geometry, fromRow, row) - GetWorksheetRowHeightRangePoints(geometry, row, fromRow));

        private static (double Width, double Height) GetWorksheetDrawingSize(
            WorksheetPdfExportPlan plan, ExcelWorksheetDrawingObjectInfo drawing) {
            if (drawing.CellOutline is { Row: > 0, Column: > 0, ToRow: int endRow, ToColumn: int endColumn } outline && endRow >= outline.Row && endColumn >= outline.Column) {
                // A drawing on its side covers cells as wide as it is high.
                return (Math.Max(0.75D, plan.Geometry.PrintedHeight(outline.ToOffsetY - outline.OffsetY) + GetWorksheetRowHeightRangePoints(plan.Geometry, outline.Row, endRow)),
                    Math.Max(0.75D, plan.Geometry.PrintedWidth(outline.ToOffsetX - outline.OffsetX) + GetWorksheetColumnWidthRangePoints(plan.Geometry, outline.Column, endColumn)));
            }
            // The members of a group keep their places in it, which are counted in cells unless one cell anchors the group.
            bool stretched = drawing.HasTwoCellAnchor || drawing.GroupMember > 0 && drawing.GroupAnchor == null, turned = drawing.CellOutline.HasValue;
            double Printed(double pixels, bool horizontal) => !stretched ? pixels * 0.75D
                : horizontal ? plan.Geometry.PrintedWidth(pixels) : plan.Geometry.PrintedHeight(pixels);
            double width = Printed(drawing.WidthPixels, !turned), height = Printed(drawing.HeightPixels, turned);
            if (drawing.ToColumn is int lastColumn && lastColumn >= drawing.Column) {
                width = plan.Geometry.PrintedWidth(drawing.ToOffsetXPixels - drawing.OffsetXPixels)
                    + GetWorksheetColumnWidthRangePoints(plan.Geometry, drawing.Column, lastColumn);
            }
            if (drawing.ToRow is int lastRow && lastRow >= drawing.Row) {
                height = plan.Geometry.PrintedHeight(drawing.ToOffsetYPixels - drawing.OffsetYPixels)
                    + GetWorksheetRowHeightRangePoints(plan.Geometry, drawing.Row, lastRow);
            }
            return (Math.Max(0.75D, width), Math.Max(0.75D, height));
        }

        // Worksheet anchors describe the frame before rotation. Page clipping and tile
        // visibility must include the corners that turn outside that frame.
        private static (double Left, double Top, double Right, double Bottom) DrawingBounds(
            ExcelWorksheetDrawingObjectInfo drawing, double x, double y, double width, double height) =>
            OfficeGeometry.GetRotatedRectangleBounds(x, y, width, height, drawing.RotationDegrees,
                x + width / 2D, y + height / 2D);

        private static bool TryGetWorksheetDrawingOffset(WorksheetPdfExportPlan plan, TableChunk chunk,
            IReadOnlyList<double> columnWidths, IReadOnlyList<double> rowHeights, ExcelWorksheetDrawingObjectInfo drawing,
            double width, double height, out double x, out double y) {
            if (drawing.CellOutline is { Row: > 0, Column: > 0 } outline) {
                // Measure from the cell the turned outline is anchored to, so a print area that holds that cell keeps the
                // drawing even when its frame starts in a later row or column. The frame shares the outline's centre.
                double frameX = plan.Geometry.PrintedWidth(outline.OffsetX) + (height - width) / 2D;
                double frameY = plan.Geometry.PrintedHeight(outline.OffsetY) + (width - height) / 2D;
                if (!TryGetWorksheetMediaOffset(plan, chunk, columnWidths, rowHeights, outline.Row, outline.Column, null,
                        frameX, frameY, DrawingBounds(drawing, frameX, frameY, width, height), out x, out y)) return false;
                x += frameX - plan.Geometry.PrintedWidth(drawing.OffsetXPixels);
                y += frameY - plan.Geometry.PrintedHeight(drawing.OffsetYPixels);
                return true;
            }
            if (drawing.GroupAnchor is { Row: > 0, Column: > 0 } group) {
                // Counted from the cell of the member, which can be printed when the corner of its group is not.
                (double shiftX, double shiftY) = GetCellDistance(plan.Geometry, drawing.Row, drawing.Column, group.Row, group.Column);
                double memberX = plan.Geometry.PrintedWidth(group.OffsetX) + group.X * 0.75D + shiftX;
                double memberY = plan.Geometry.PrintedHeight(group.OffsetY) + group.Y * 0.75D + shiftY;
                if (!TryGetWorksheetMediaOffset(plan, chunk, columnWidths, rowHeights, drawing.Row, drawing.Column, null,
                        memberX, memberY, DrawingBounds(drawing, memberX, memberY, width, height), out x, out y)) return false;
                x += memberX - plan.Geometry.PrintedWidth(drawing.OffsetXPixels);
                y += memberY - plan.Geometry.PrintedHeight(drawing.OffsetYPixels);
                return true;
            }
            var bounds = DrawingBounds(drawing, plan.Geometry.PrintedWidth(drawing.OffsetXPixels), plan.Geometry.PrintedHeight(drawing.OffsetYPixels), width, height);
            return TryGetWorksheetMediaOffset(plan, chunk, columnWidths, rowHeights, drawing.Row, drawing.Column,
                drawing.Absolute is { } p ? (PixelsToPoints(p.X), PixelsToPoints(p.Y)) : null,
                plan.Geometry.PrintedWidth(drawing.OffsetXPixels), plan.Geometry.PrintedHeight(drawing.OffsetYPixels), bounds, out x, out y);
        }

        private static void AddWorksheetSceneDrawingObject(
            PdfCore.PdfPageCanvas canvas, WorksheetPdfExportPlan plan, ExcelWorksheetDrawingObjectInfo drawing, TableChunk chunk,
            IReadOnlyList<double> columnWidths, IReadOnlyList<double> rowHeights,
            double sceneX, double sceneY, double scale, Func<double, double, double, double, bool>? visible = null) {
            double tableWidth = Math.Max(1D, columnWidths.Sum());
            (double width, double height) = GetWorksheetDrawingSize(plan, drawing);
            if (!TryGetWorksheetDrawingOffset(plan, chunk, columnWidths, rowHeights, drawing,
                    width, height, out double x, out double y)) return;
            double drawingX = GetWorksheetSceneObjectX(plan, tableWidth, x + plan.Geometry.PrintedWidth(drawing.OffsetXPixels), width);
            if (visible != null) {
                var bounds = DrawingBounds(drawing, drawingX, y + plan.Geometry.PrintedHeight(drawing.OffsetYPixels), width, height);
                if (!visible(sceneX + bounds.Left * scale, sceneY + bounds.Top * scale,
                        (bounds.Right - bounds.Left) * scale, (bounds.Bottom - bounds.Top) * scale)) return;
            }
            ExcelVisualDrawingObject visual = drawing.ToVisual(0D, 0D, width / 0.75D, height / 0.75D, plan.SheetName);
            // DrawingML's shared visual model uses logical 96-DPI pixels. PDF uses points.
            var scene = ExcelRangeImageRenderer.CreateOfficeDrawing(visual, 0.75D * scale, plan.TextMeasurer?.MeasureText);
            double left = sceneX + drawingX * scale - scene.OffsetX;
            double top = sceneY + (y + plan.Geometry.PrintedHeight(drawing.OffsetYPixels)) * scale - scene.OffsetY;
            var style = new PdfCore.PdfDrawingStyle { AltText = string.IsNullOrWhiteSpace(drawing.Text) ? drawing.Name : drawing.Text };
            if (drawing.SmartArt != null) {
                // Shapes of some diagrams start outside its frame.
                canvas.DrawingForClippedRendering(scene.Drawing, left, top, scene.Drawing.Width, scene.Drawing.Height, style);
                return;
            }
            canvas.Drawing(scene.Drawing, global::OfficeIMO.OfficeLength.Points(left), global::OfficeIMO.OfficeLength.Points(top),
                global::OfficeIMO.OfficeLength.Points(scene.Drawing.Width), global::OfficeIMO.OfficeLength.Points(scene.Drawing.Height), style);
        }
    }
}
