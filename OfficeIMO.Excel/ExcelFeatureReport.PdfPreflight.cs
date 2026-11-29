using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Utilities;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private static bool IsHiddenSheet(DocumentFormat.OpenXml.Spreadsheet.Sheet sheet) {
            return sheet.State?.Value == DocumentFormat.OpenXml.Spreadsheet.SheetStateValues.Hidden
                   || sheet.State?.Value == DocumentFormat.OpenXml.Spreadsheet.SheetStateValues.VeryHidden;
        }

        private static bool HasWorkbookRecalculationRequest(DocumentFormat.OpenXml.Spreadsheet.Workbook workbook) {
            var properties = workbook.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.CalculationProperties>();
            return properties?.ForceFullCalculation?.Value == true
                   || properties?.FullCalculationOnLoad?.Value == true;
        }

        private static IEnumerable<string> DescribeWorkbookRecalculationRequest(DocumentFormat.OpenXml.Spreadsheet.Workbook workbook) {
            var properties = workbook.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.CalculationProperties>();
            if (properties?.ForceFullCalculation?.Value == true) {
                yield return "Workbook calculation properties set forceFullCalc.";
            }

            if (properties?.FullCalculationOnLoad?.Value == true) {
                yield return "Workbook calculation properties set fullCalcOnLoad.";
            }
        }

        private static void AddUnsupportedHeaderFooterImages(ExcelSheet.ExcelHeaderFooterInfo headerFooter, string sheetName, ref int count, List<string> details) {
            AddUnsupportedHeaderFooterImage(headerFooter.HeaderLeftImage, sheetName, "header left", ref count, details);
            AddUnsupportedHeaderFooterImage(headerFooter.HeaderCenterImage, sheetName, "header center", ref count, details);
            AddUnsupportedHeaderFooterImage(headerFooter.HeaderRightImage, sheetName, "header right", ref count, details);
            AddUnsupportedHeaderFooterImage(headerFooter.FooterLeftImage, sheetName, "footer left", ref count, details);
            AddUnsupportedHeaderFooterImage(headerFooter.FooterCenterImage, sheetName, "footer center", ref count, details);
            AddUnsupportedHeaderFooterImage(headerFooter.FooterRightImage, sheetName, "footer right", ref count, details);
        }

        private static void AddUnsupportedHeaderFooterImage(ExcelHeaderFooterImageInfo? image, string sheetName, string location, ref int count, List<string> details) {
            if (image == null || IsPdfSupportedHeaderFooterImage(image, out string reason)) {
                return;
            }

            count++;
            details.Add($"{sheetName} {location}: {reason}");
        }

        private static void AddUnsupportedPrintArea(ExcelSheet sheet, string sheetName, ref int count, List<string> details) {
            foreach (string area in sheet.GetPrintAreaParts()) {
                if (sheet.TryParsePrintAreaReference(area, out _)) continue;
                count++;
                details.Add($"{sheetName}: {area} is not a valid local print-area reference; PDF export rejects it instead of expanding the printed range.");
            }
        }

        private static void AddUnrenderedDrawingShapes(WorksheetPart worksheetPart, string sheetName, ref int count, List<string> details) {
            IReadOnlyList<ExcelWorksheetDrawingObjectInfo> drawings = ExcelWorksheetDrawingObjectResolver.FindDrawingObjects(worksheetPart);
            if (drawings.Count == 0) {
                return;
            }

            foreach (ExcelWorksheetDrawingObjectInfo drawing in drawings.Where(drawing => !drawing.IsRenderable)) {
                count++;
                string source = drawing.CellReference == null ? sheetName : sheetName + "!" + drawing.CellReference;
                details.Add($"{source}: {drawing.Name} ({drawing.Kind})");
            }
        }

        private void AddUnsupportedWorksheetHyperlinks(
            WorkbookPart workbookPart,
            IReadOnlyList<DocumentFormat.OpenXml.Spreadsheet.Sheet> sheets,
            WorksheetPart worksheetPart,
            string sheetName,
            ref int count,
            List<string> details) {
            var hyperlinks = worksheetPart.Worksheet?.Elements<DocumentFormat.OpenXml.Spreadsheet.Hyperlinks>().FirstOrDefault();
            if (hyperlinks == null) {
                return;
            }

            foreach (var hyperlink in hyperlinks.Elements<DocumentFormat.OpenXml.Spreadsheet.Hyperlink>()) {
                if (hyperlink.Id != null) {
                    continue;
                }

                string? location = hyperlink.Location?.Value;
                if (string.IsNullOrWhiteSpace(location)) {
                    continue;
                }

                if (!TryResolveInternalHyperlinkTarget(sheetName, location!, out string targetSheetName, out string targetCellReference)) {
                    count++;
                    details.Add($"{sheetName}: {hyperlink.Reference?.Value ?? "hyperlink"} -> {location} is not a worksheet cell target supported by the first-party PDF hyperlink writer.");
                    continue;
                }

                if (!IsDefaultPdfExportedCell(workbookPart, sheets, targetSheetName, targetCellReference, out string reason)) {
                    count++;
                    details.Add($"{sheetName}: {hyperlink.Reference?.Value ?? "hyperlink"} -> {location} is skipped by the first-party PDF hyperlink writer because {reason}");
                }
            }
        }

        private static void AddUnsupportedDrawingHyperlinks(WorksheetPart worksheetPart, string sheetName, ref int count, List<string> details) {
            foreach (OpenXmlPart part in EnumeratePartAndChildren(worksheetPart, new HashSet<Uri>())) {
                if (part == worksheetPart) {
                    continue;
                }

                foreach (HyperlinkRelationship relationship in part.HyperlinkRelationships) {
                    count++;
                    details.Add($"{sheetName}: {part.Uri} {relationship.Id} -> {relationship.Uri}");
                }

                foreach (ExternalRelationship relationship in part.ExternalRelationships.Where(IsHyperlinkRelationship)) {
                    count++;
                    details.Add($"{sheetName}: {part.Uri} {relationship.Id} -> {relationship.Uri}");
                }
            }
        }

        private static bool TryResolveInternalHyperlinkTarget(string currentSheetName, string location, out string sheetName, out string cellReference) {
            sheetName = currentSheetName;
            cellReference = string.Empty;

            string targetReference = location;
            if (SheetNameLookup.TryParseSheetQualifiedReference(location, out string parsedSheetName, out string parsedReference, allowExternalWorkbookReferences: false)) {
                sheetName = parsedSheetName;
                targetReference = parsedReference;
            }

            return TryGetTopLeftCellReference(targetReference, out cellReference);
        }

        private bool IsDefaultPdfExportedCell(
            WorkbookPart workbookPart,
            IReadOnlyList<DocumentFormat.OpenXml.Spreadsheet.Sheet> sheets,
            string sheetName,
            string cellReference,
            out string reason) {
            var sheet = SheetNameLookup.FindByRequestedName(sheets, sheetName, static tab => tab.Name?.Value);
            if (sheet == null || string.IsNullOrWhiteSpace(sheet.Id?.Value)) {
                reason = $"target sheet '{sheetName}' was not found.";
                return false;
            }

            if (IsHiddenSheet(sheet)) {
                reason = $"target sheet '{sheetName}' is hidden and skipped by default PDF export.";
                return false;
            }

            if (workbookPart.GetPartById(sheet.Id!.Value!) is not WorksheetPart worksheetPart) {
                reason = $"target sheet '{sheetName}' is not a worksheet.";
                return false;
            }

            if (!TryGetTopLeftCellReference(cellReference, out string normalizedCellReference)
                || !ExcelA1.TryParseCellReferenceFast(normalizedCellReference, out int targetRow, out int targetColumn)) {
                reason = $"target cell '{cellReference}' is not a supported A1 reference.";
                return false;
            }

            ExcelSheet? targetSheet = Sheets.FirstOrDefault(candidate => string.Equals(candidate.Name, sheetName, StringComparison.OrdinalIgnoreCase));
            if (targetSheet == null || !IsDefaultPdfSelectedCell(targetSheet, targetRow, targetColumn)) {
                reason = $"target cell '{sheetName}!{normalizedCellReference}' is hidden or outside the selected print areas and titles.";
                return false;
            }
            if (targetSheet.GetPrintAreaParts().Count > 0) {
                reason = string.Empty;
                return true;
            }

            if (!TryGetWorksheetUsedRange(worksheetPart, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                reason = $"target sheet '{sheetName}' has no exported cells in the default PDF range.";
                return false;
            }

            if (targetRow < firstRow || targetRow > lastRow || targetColumn < firstColumn || targetColumn > lastColumn) {
                reason = $"target cell '{sheetName}!{normalizedCellReference}' is outside the default PDF exported range {ExcelA1.CellReference(firstRow, firstColumn)}:{ExcelA1.CellReference(lastRow, lastColumn)}.";
                return false;
            }

            reason = string.Empty;
            return true;
        }

        private static bool TryGetWorksheetUsedRange(WorksheetPart worksheetPart, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn) {
            firstRow = int.MaxValue;
            firstColumn = int.MaxValue;
            lastRow = 0;
            lastColumn = 0;

            foreach (var cell in worksheetPart.Worksheet?.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>() ?? Enumerable.Empty<DocumentFormat.OpenXml.Spreadsheet.Cell>()) {
                string? reference = cell.CellReference?.Value;
                if (!ExcelA1.TryParseCellReferenceFast(reference, out int row, out int column)) {
                    continue;
                }

                firstRow = Math.Min(firstRow, row);
                firstColumn = Math.Min(firstColumn, column);
                lastRow = Math.Max(lastRow, row);
                lastColumn = Math.Max(lastColumn, column);
            }

            return lastRow > 0 && lastColumn > 0;
        }

        private static bool TryGetTopLeftCellReference(string referenceToken, out string cellReference) {
            cellReference = string.Empty;
            if (string.IsNullOrWhiteSpace(referenceToken)) {
                return false;
            }

            string token = referenceToken.Trim().Replace("$", string.Empty);
            if (ExcelA1.TryParseRange(token, out int firstRow, out int firstColumn, out _, out _)) {
                cellReference = ExcelA1.CellReference(firstRow, firstColumn);
                return true;
            }

            if (!ExcelA1.TryParseCellReferenceFast(token, out int row, out int column)) {
                return false;
            }

            cellReference = ExcelA1.CellReference(row, column);
            return true;
        }

        private static bool IsPdfSupportedChartType(OfficeChartType chartType) {
            switch (chartType) {
                case OfficeChartType.ColumnClustered:
                case OfficeChartType.Column3DClustered:
                case OfficeChartType.ColumnStacked:
                case OfficeChartType.Column3DStacked:
                case OfficeChartType.ColumnStacked100:
                case OfficeChartType.Column3DStacked100:
                case OfficeChartType.BarClustered:
                case OfficeChartType.Bar3DClustered:
                case OfficeChartType.BarStacked:
                case OfficeChartType.Bar3DStacked:
                case OfficeChartType.BarStacked100:
                case OfficeChartType.Bar3DStacked100:
                case OfficeChartType.Line:
                case OfficeChartType.Line3D:
                case OfficeChartType.LineStacked:
                case OfficeChartType.LineStacked100:
                case OfficeChartType.Area:
                case OfficeChartType.Area3D:
                case OfficeChartType.AreaStacked:
                case OfficeChartType.Area3DStacked:
                case OfficeChartType.AreaStacked100:
                case OfficeChartType.Area3DStacked100:
                case OfficeChartType.Scatter:
                case OfficeChartType.Radar:
                case OfficeChartType.Pie:
                case OfficeChartType.Pie3D:
                case OfficeChartType.PieOfPie:
                case OfficeChartType.BarOfPie:
                case OfficeChartType.Doughnut:
                case OfficeChartType.Stock:
                case OfficeChartType.Surface:
                case OfficeChartType.SurfaceWireframe:
                case OfficeChartType.SurfaceContour:
                case OfficeChartType.SurfaceContourWireframe:
                    return true;
                default:
                    return false;
            }
        }

        private static bool HasRenderablePdfChartData(ExcelChartInfo snapshot) {
            return snapshot.Data.Categories.Count > 0 && snapshot.Data.Series.Count > 0;
        }

        private static List<string> GetPdfUnsupportedComboChartDetails(ExcelChartInfo snapshot, string sheetName) {
            var details = new List<string>();
            bool hasMixedSeries = snapshot.Data.Series.Any(series =>
                series.ChartType.HasValue && series.ChartType.Value != snapshot.ChartType);
            if (!hasMixedSeries) {
                return details;
            }

            if (!ExcelRangeImageRenderer.TryMapSeriesRenderKind(snapshot.ChartType, out _, out _)) {
                details.Add($"{sheetName}: combo-chart base type {snapshot.ChartType} is not Cartesian ({GetChartDisplayName(snapshot)})");
                return details;
            }

            foreach (ExcelChartSeries series in snapshot.Data.Series) {
                OfficeChartType effectiveType = series.ChartType ?? snapshot.ChartType;
                if (effectiveType == snapshot.ChartType) {
                    continue;
                }

                if (ExcelRangeImageRenderer.TryMapCompatibleComboSeriesRenderKind(
                        snapshot.ChartType,
                        effectiveType,
                        out _,
                        out _,
                        out string? unsupportedReason)) {
                    continue;
                }

                details.Add(
                    $"{sheetName}: combo-chart series '{series.Name}' uses unsupported type {effectiveType}: {unsupportedReason} ({GetChartDisplayName(snapshot)})");
            }

            return details;
        }

        private static string GetSafeChartDisplayName(ExcelChart chart) {
            try {
                if (!string.IsNullOrWhiteSpace(chart.Title)) {
                    return chart.Title!;
                }
            } catch {
                // Dangling chart relationships can make title lookup fail; fall back to frame metadata.
            }

            string name = chart.Name;
            if (!string.IsNullOrWhiteSpace(name)) {
                return name;
            }

            try {
                return chart.ChartType.ToString();
            } catch {
                return "unnamed chart";
            }
        }

        private static string GetChartDisplayName(ExcelChartInfo snapshot) {
            if (!string.IsNullOrWhiteSpace(snapshot.Title)) {
                return snapshot.Title!;
            }

            return string.IsNullOrWhiteSpace(snapshot.Name) ? snapshot.ChartType.ToString() : snapshot.Name;
        }

        private static bool IsPdfSupportedWorksheetImage(ExcelImage image, out string reason) {
            string contentType = image.ContentType;
            byte[] bytes = Array.Empty<byte>();
            // PDF export draws an SVG picture as vectors when it can and otherwise uses its raster fallback,
            // so preflight checks the fallback that every SVG picture can export.
            bool rasterFallback = false;
            if (!IsPdfSupportedImageContentType(contentType) && image.TryGetRasterFallback(out byte[] fallback, out string fallbackType)) {
                bytes = fallback;
                contentType = fallbackType;
                rasterFallback = true;
            }
            if (!IsPdfSupportedImageContentType(contentType)) {
                reason = $"content type '{contentType}' is not supported by the first-party PDF image writer.";
                return false;
            }

            if (image.Width <= OfficeLength.Zero || image.Height <= OfficeLength.Zero) {
                reason = "image has non-positive dimensions.";
                return false;
            }

            if (!rasterFallback && !image.TryReadBytes(out bytes)) {
                reason = "image bytes are empty or exceed the PDF preflight source-image limit.";
                return false;
            }

            if (!OfficeImagePdfCompatibility.TryValidate(bytes, out OfficeImageInfo? imageInfo, out string? unsupportedReason)) {
                reason = unsupportedReason ?? "image bytes are not supported by the first-party PDF image writer.";
                return false;
            }

            if (OfficeImagePdfCompatibility.TryGetSupportedContentTypeFormat(contentType, out OfficeImageFormat declaredFormat) &&
                imageInfo!.Format != declaredFormat) {
                reason = $"image bytes were declared as {GetPdfImageFormatDisplayName(declaredFormat)} but detected as {imageInfo.Format}.";
                return false;
            }

            reason = string.Empty;
            return true;
        }

        private static bool IsPdfSupportedHeaderFooterImage(ExcelHeaderFooterImageInfo image, out string reason) {
            if (!IsPdfSupportedImageContentType(image.ContentType)) {
                reason = $"content type '{image.ContentType}' is not supported by the first-party PDF image writer.";
                return false;
            }

            if (image.Width <= OfficeLength.Zero || image.Height <= OfficeLength.Zero) {
                reason = "image has non-positive dimensions.";
                return false;
            }

            if (image.Bytes.Length == 0) {
                reason = "image has empty bytes.";
                return false;
            }

            if (!OfficeImagePdfCompatibility.TryValidate(image.Bytes, out OfficeImageInfo? imageInfo, out string? unsupportedReason)) {
                reason = unsupportedReason ?? "image bytes are not supported by the first-party PDF image writer.";
                return false;
            }

            if (OfficeImagePdfCompatibility.TryGetSupportedContentTypeFormat(image.ContentType, out OfficeImageFormat declaredFormat) &&
                imageInfo!.Format != declaredFormat) {
                reason = $"image bytes were declared as {GetPdfImageFormatDisplayName(declaredFormat)} but detected as {imageInfo.Format}.";
                return false;
            }

            reason = string.Empty;
            return true;
        }

        private static bool IsSupportedPdfExternalHyperlink(Uri uri) {
            return uri.IsAbsoluteUri;
        }

        private static bool IsPdfSupportedImageContentType(string contentType) {
            return OfficeImagePdfCompatibility.IsSupportedContentType(contentType);
        }

        private static string GetPdfImageFormatDisplayName(OfficeImageFormat format) =>
            format == OfficeImageFormat.Jpeg ? "JPEG" : format.ToString().ToUpperInvariant();

        private static bool IsHyperlinkRelationship(ExternalRelationship relationship) {
            return relationship.RelationshipType.EndsWith("/hyperlink", StringComparison.OrdinalIgnoreCase);
        }
    }
}
