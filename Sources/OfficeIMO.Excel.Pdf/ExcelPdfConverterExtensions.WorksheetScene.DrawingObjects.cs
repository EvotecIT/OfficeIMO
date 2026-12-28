using OfficeIMO.Drawing;
using OfficeIMO.Excel.Utilities;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static IReadOnlyList<ExcelWorksheetDrawingObjectInfo> ReadWorksheetDrawingObjects(
            ExcelSheet? sheet, ExcelPdfExportOptions options, string sheetName,
            WorksheetDrawingFilter filter, ExcelSourceImageBudget budget, WorksheetGeometryData geometry) {
            if (sheet == null || !options.Uses(ExcelPdfWorksheetFeatures.Images)) return Array.Empty<ExcelWorksheetDrawingObjectInfo>();
            var result = new List<ExcelWorksheetDrawingObjectInfo>();
            foreach (var drawing in ExcelWorksheetDrawingObjectResolver.FindDrawingObjects(sheet, leavesOutHidden: filter.HiddenCells != null,
                drawsSmartArt: DrawsWorksheetSmartArt(options))) {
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

        private static void MeasureObjectPictures(IReadOnlyList<WorksheetPdfExportPlan> plans) {
            foreach (WorksheetPdfExportPlan plan in plans) {
                foreach (WorksheetImageExportData image in plan.Images) {
                    if (image.ObjectCells is not { ToRow: int toRow, ToColumn: int toColumn } cells) continue;
                    image.WidthPoints = Math.Max(0.75D, (cells.ToOffsetX - cells.OffsetX).ToPoints()
                        + GetWorksheetColumnWidthRangePoints(plan.Geometry, cells.Column, toColumn));
                    image.HeightPoints = Math.Max(0.75D, (cells.ToOffsetY - cells.OffsetY).ToPoints()
                        + GetWorksheetRowHeightRangePoints(plan.Geometry, cells.Row, toRow));
                }
            }
        }

        private static double GetWorksheetColumnWidthRangePoints(WorksheetGeometryData geometry, int firstColumn, int endColumn) {
            double total = 0D;
            for (int column = firstColumn; column < endColumn; column++) total += GetWorksheetColumnWidthPoints(geometry, column);
            return total;
        }

        private static (double Width, double Height) GetWorksheetDrawingSize(
            WorksheetPdfExportPlan plan, ExcelWorksheetDrawingObjectInfo drawing) {
            double width = PixelsToPoints(drawing.WidthPixels);
            double height = PixelsToPoints(drawing.HeightPixels);
            if (drawing.ToColumn is int lastColumn && lastColumn >= drawing.Column) {
                width = PixelsToPoints(drawing.ToOffsetXPixels - drawing.OffsetXPixels)
                    + GetWorksheetColumnWidthRangePoints(plan.Geometry, drawing.Column, lastColumn);
            }
            if (drawing.ToRow is int lastRow && lastRow >= drawing.Row) {
                height = PixelsToPoints(drawing.ToOffsetYPixels - drawing.OffsetYPixels)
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
                double frameX = PixelsToPoints(outline.OffsetX) + (height - width) / 2D;
                double frameY = PixelsToPoints(outline.OffsetY) + (width - height) / 2D;
                if (!TryGetWorksheetMediaOffset(plan, chunk, columnWidths, rowHeights, outline.Row, outline.Column, null,
                        frameX, frameY, DrawingBounds(drawing, frameX, frameY, width, height), out x, out y)) return false;
                x += frameX - PixelsToPoints(drawing.OffsetXPixels);
                y += frameY - PixelsToPoints(drawing.OffsetYPixels);
                return true;
            }
            var bounds = DrawingBounds(drawing, PixelsToPoints(drawing.OffsetXPixels), PixelsToPoints(drawing.OffsetYPixels), width, height);
            return TryGetWorksheetMediaOffset(plan, chunk, columnWidths, rowHeights, drawing.Row, drawing.Column,
                drawing.Absolute is { } p ? (PixelsToPoints(p.X), PixelsToPoints(p.Y)) : null,
                PixelsToPoints(drawing.OffsetXPixels), PixelsToPoints(drawing.OffsetYPixels), bounds, out x, out y);
        }

        private static void AddWorksheetSceneDrawingObjects(
            PdfCore.PdfPageCanvas canvas, WorksheetPdfExportPlan plan, TableChunk chunk,
            IReadOnlyList<double> columnWidths, IReadOnlyList<double> rowHeights,
            double sceneX, double sceneY, double scale, Func<double, double, double, double, bool>? visible = null) {
            double tableWidth = Math.Max(1D, columnWidths.Sum());
            foreach (var drawing in plan.DrawingObjects.OrderBy(drawing => drawing.Order)) {
                (double width, double height) = GetWorksheetDrawingSize(plan, drawing);
                if (!TryGetWorksheetDrawingOffset(plan, chunk, columnWidths, rowHeights, drawing,
                        width, height, out double x, out double y)) continue;
                double drawingX = GetWorksheetSceneObjectX(plan, tableWidth, x + PixelsToPoints(drawing.OffsetXPixels), width);
                if (visible != null) {
                    var bounds = DrawingBounds(drawing, drawingX, y + PixelsToPoints(drawing.OffsetYPixels), width, height);
                    if (!visible(sceneX + bounds.Left * scale, sceneY + bounds.Top * scale,
                            (bounds.Right - bounds.Left) * scale, (bounds.Bottom - bounds.Top) * scale)) continue;
                }
                ExcelVisualDrawingObject visual = drawing.ToVisual(0D, 0D, width / 0.75D, height / 0.75D, plan.SheetName);
                // DrawingML's shared visual model uses logical 96-DPI pixels. PDF uses points.
                var scene = ExcelRangeImageRenderer.CreateOfficeDrawing(visual, 0.75D * scale, plan.TextMeasurer?.MeasureText);
                double left = sceneX + drawingX * scale - scene.OffsetX;
                double top = sceneY + (y + PixelsToPoints(drawing.OffsetYPixels)) * scale - scene.OffsetY;
                var style = new PdfCore.PdfDrawingStyle { AltText = string.IsNullOrWhiteSpace(drawing.Text) ? drawing.Name : drawing.Text };
                if (drawing.SmartArt != null) {
                    // Shapes of some diagrams start outside its frame.
                    canvas.DrawingForClippedRendering(scene.Drawing, left, top, scene.Drawing.Width, scene.Drawing.Height, style);
                    continue;
                }
                canvas.Drawing(scene.Drawing, global::OfficeIMO.OfficeLength.Points(left), global::OfficeIMO.OfficeLength.Points(top),
                    global::OfficeIMO.OfficeLength.Points(scene.Drawing.Width), global::OfficeIMO.OfficeLength.Points(scene.Drawing.Height), style);
            }
        }
    }
}
