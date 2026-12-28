using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Utilities;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private const int ReportWorksheetMarkup = OfficeXmlNamespaces.SpreadsheetML;

        private static bool IsHiddenSheet(OfficeXmlNode sheet) => sheet.Attribute("state") is "hidden" or "veryHidden";

        private static bool HasWorkbookRecalculationRequest(OfficeXmlNode workbook) {
            OfficeXmlNode properties = workbook.Child(ReportWorksheetMarkup, "calcPr");
            return properties.BooleanAttribute("forceFullCalc") == true || properties.BooleanAttribute("fullCalcOnLoad") == true;
        }

        private static IEnumerable<string> DescribeWorkbookRecalculationRequest(OfficeXmlNode workbook) {
            OfficeXmlNode properties = workbook.Child(ReportWorksheetMarkup, "calcPr");
            if (properties.BooleanAttribute("forceFullCalc") == true) {
                yield return "Workbook calculation properties set forceFullCalc.";
            }

            if (properties.BooleanAttribute("fullCalcOnLoad") == true) {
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

        private static void AddUnrenderedDrawingShapes(ExcelSheet sheet, string sheetName, ref int count, List<string> details) {
            IReadOnlyList<ExcelWorksheetDrawingObjectInfo> drawings = ExcelWorksheetDrawingObjectResolver.FindDrawingObjects(sheet, drawsSmartArt: true);
            if (drawings.Count == 0) {
                return;
            }

            foreach (ExcelWorksheetDrawingObjectInfo drawing in drawings) {
                string source = drawing.CellReference == null ? sheetName : sheetName + "!" + drawing.CellReference;
                if (!drawing.IsRenderable) {
                    count++;
                    details.Add($"{source}: {drawing.Name} ({drawing.Kind})");
                    continue;
                }
                foreach (string omission in drawing.SmartArt?.Omissions ?? Array.Empty<string>()) {
                    count++;
                    details.Add($"{source}: {drawing.Name} ({drawing.Kind}), {omission}");
                }
            }
        }

        private void AddUnsupportedWorksheetHyperlinks(
            ExcelPartRef workbookPart,
            IReadOnlyList<OfficeXmlNode> sheets,
            OfficeXmlNode worksheet,
            string sheetName,
            ref int count,
            List<string> details) {
            OfficeXmlNode links = worksheet.Child(ReportWorksheetMarkup, "hyperlinks");
            foreach (OfficeXmlNode hyperlink in links.Children(ReportWorksheetMarkup, "hyperlink")) {
                if (hyperlink.Attribute(OfficeXmlNamespaces.Relationships, "id") != null) continue;

                string? location = hyperlink.Attribute("location");
                if (string.IsNullOrWhiteSpace(location)) continue;
                string reference = hyperlink.Attribute("ref") ?? "hyperlink";

                if (!TryResolveInternalHyperlinkTarget(sheetName, location!, out string targetSheetName, out string targetCellReference)) {
                    count++;
                    details.Add($"{sheetName}: {reference} -> {location} is not a worksheet cell target supported by the first-party PDF hyperlink writer.");
                    continue;
                }

                if (!IsDefaultPdfExportedCell(workbookPart, sheets, targetSheetName, targetCellReference, out string reason)) {
                    count++;
                    details.Add($"{sheetName}: {reference} -> {location} is skipped by the first-party PDF hyperlink writer because {reason}");
                }
            }
        }

        private static void AddUnsupportedDrawingHyperlinks(ExcelPartRef worksheetPart, string sheetName, ref int count, List<string> details) {
            foreach (ExcelPartRef part in EnumeratePartAndChildren(worksheetPart, new HashSet<Uri>())) {
                if (part == worksheetPart) {
                    continue;
                }

                foreach ((string id, Uri target, _) in part.Hyperlinks()) {
                    count++;
                    details.Add($"{sheetName}: {part.Uri} {id} -> {target}");
                }

                foreach (var relationship in ReadExternalRelationships(part).Where(relationship => IsHyperlinkRelationship(relationship.Type))) {
                    count++;
                    details.Add($"{sheetName}: {part.Uri} {relationship.Id} -> {relationship.Target}");
                }
            }
        }

        /// <summary>The part's external relationships, apart from its hyperlink relationships, in relationship order.</summary>
        private static IEnumerable<(string Id, Uri Target, string Type)> ReadExternalRelationships(ExcelPartRef part) {
            var hyperlinkIds = new HashSet<string>(part.Hyperlinks().Select(hyperlink => hyperlink.Id), StringComparer.Ordinal);
            foreach ((string id, _, _, bool external) in part.ReferenceRelationships()) {
                if (!external || hyperlinkIds.Contains(id)) continue;
                if (part.GetExternalRelationship(id) is (string type, Uri target)) yield return (id, target, type);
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
            ExcelPartRef workbookPart,
            IReadOnlyList<OfficeXmlNode> sheets,
            string sheetName,
            string cellReference,
            out string reason) {
            int sheetIndex = SheetNameLookup.IndexOf(sheets, sheetName, static tab => tab.Attribute("name"));
            OfficeXmlNode sheet = sheetIndex < 0 ? default : sheets[sheetIndex];
            string? relationshipId = sheet.Attribute(OfficeXmlNamespaces.Relationships, "id");
            if (sheet.IsNone || string.IsNullOrWhiteSpace(relationshipId)) {
                reason = $"target sheet '{sheetName}' was not found.";
                return false;
            }

            if (IsHiddenSheet(sheet)) {
                reason = $"target sheet '{sheetName}' is hidden and skipped by default PDF export.";
                return false;
            }

            if (workbookPart.GetRequiredPartById(relationshipId!).Kind != ExcelPartKind.Worksheet) {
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

            if (!TryGetWorksheetUsedRange(targetSheet, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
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

        private static bool TryGetWorksheetUsedRange(ExcelSheet sheet, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn) {
            firstRow = int.MaxValue;
            firstColumn = int.MaxValue;
            lastRow = 0;
            lastColumn = 0;

            foreach (ExcelWorksheetScan.CellValueView cell in ExcelWorksheetScan.ReadCells(sheet.GetOrCreateSheetData())) {
                string? reference = cell.Reference;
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
            return snapshot.SourceData.Categories.Count > 0 && snapshot.SourceData.Series.Count > 0;
        }

        private static List<string> GetPdfUnsupportedComboChartDetails(ExcelChartInfo snapshot, string sheetName) {
            var details = new List<string>();
            bool hasMixedSeries = snapshot.SourceData.Series.Any(series =>
                series.ChartType.HasValue && series.ChartType.Value != snapshot.ChartType);
            if (!hasMixedSeries) {
                return details;
            }

            if (!ExcelRangeImageRenderer.TryMapSeriesRenderKind(snapshot.ChartType, out _, out _)) {
                details.Add($"{sheetName}: combo-chart base type {snapshot.ChartType} is not Cartesian ({GetChartDisplayName(snapshot)})");
                return details;
            }

            foreach (ExcelChartSeries series in snapshot.SourceData.Series) {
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

        private static bool IsHyperlinkRelationship(string relationshipType) {
            return relationshipType.EndsWith("/hyperlink", StringComparison.OrdinalIgnoreCase);
        }
    }
}
