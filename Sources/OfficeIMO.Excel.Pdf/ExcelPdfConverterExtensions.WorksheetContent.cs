using OfficeIMO.Excel.Utilities;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static void ApplyWorksheetPageSetup(PdfCore.PdfPageBuilder page, ExcelSheetPageSetup? pageSetup, ExcelPdfExportOptions options) {
            if (ShouldApplyPageSize(options, pageSetup)) {
                page.Size(GetEffectivePageSize(options, pageSetup));
            }

            // The sheet scene, the header band and the page share one set of margins, so the
            // body and the running lines line up even when the workbook stores no margins.
            page.Margin(GetEffectiveMargins(options, pageSetup));
        }

        private static bool ShouldApplyPageSize(ExcelPdfExportOptions options, ExcelSheetPageSetup? pageSetup) {
            if (options.PageSize.HasValue) {
                return true;
            }

            if (options.HasExplicitPdfPageSizeConfiguration) {
                return false;
            }

            return options.Uses(ExcelPdfWorksheetFeatures.PageSetup) && pageSetup != null;
        }

        private static global::OfficeIMO.OfficeInsets ToPdfMargins(ExcelSheetPageMargins margins) {
            return new global::OfficeIMO.OfficeInsets(margins.Left,margins.Top,margins.Right,margins.Bottom);
        }

        private static IReadOnlyList<string> GetSheetNames(ExcelDocument document, ExcelPdfExportOptions options) =>
            OfficeSheetSelector.ResolveMany(document, options.Sheets).Select(sheet => sheet.Name).ToArray();

        private static bool HasExplicitSheetSelection(ExcelPdfExportOptions options) {
            return options.Sheets != null && options.Sheets.Count > 0;
        }

        private static bool ShouldSkipWorkbookSheet(ExcelSheet? workbookSheet, ExcelPdfExportOptions options, bool hasExplicitSheetSelection) {
            return !hasExplicitSheetSelection
                   && options.Uses(ExcelPdfWorksheetFeatures.SheetVisibility)
                   && (workbookSheet?.Hidden == true || workbookSheet?.Document.SourceLayout?.UnprintedSheets.Contains(workbookSheet.Name) == true);
        }

        /// <summary>The cells of a picture, its size before it is turned and the offset of that frame from its first cell in points.</summary>
        private static (ExcelVisibleDrawingAnchor Cells, OfficeLength Width, OfficeLength Height, double X, double Y) MeasureImage(ExcelImage image,
            ExcelWorksheetGeometryIndex? hiddenCells, bool defaultRowsHidden, ExcelWorksheetGeometryIndex cellSizes) {
            ExcelVisibleDrawingAnchor cells = image.ReadCellAnchor(hiddenCells, defaultRowsHidden, cellSizes);
            if (cells.IsHidden) return (cells, default, default, 0D, 0D);
            (OfficeLength width, OfficeLength height) = image.GetFrameSize(cellSizes);
            if (cells.IsAdjusted) (width, height) = image.IsQuarterTurned ? (cells.Height, cells.Width) : (cells.Width, cells.Height);
            // The cell anchor surrounds the turned outline; the PDF writer turns the image's own frame.
            double shift = image.IsQuarterTurned && !image.HasAbsoluteAnchor ? (height.ToPoints() - width.ToPoints()) / 2D : 0D;
            return (cells, width, height, cells.OffsetX.ToPoints() + shift, cells.OffsetY.ToPoints() - shift);
        }

        private static IReadOnlyList<WorksheetImageExportData> ReadWorksheetImages(ExcelSheet? workbookSheet,
            ExcelPdfExportOptions options, string sheetName, WorksheetDrawingFilter filter,
            ExcelSourceImageBudget budget, WorksheetGeometryData geometry, Lazy<ExcelWorksheetGeometryIndex> cellSizes) {
            if (!options.Uses(ExcelPdfWorksheetFeatures.Images) || workbookSheet == null) {
                return Array.Empty<WorksheetImageExportData>();
            }

            var images = new List<WorksheetImageExportData>();
            foreach (ExcelImage image in workbookSheet.Images.OrderBy(image => image.RowIndex).ThenBy(image => image.ColumnIndex)) {
                options.CancellationToken.ThrowIfCancellationRequested();
                bool isAbsolute = image.HasAbsoluteAnchor;
                (ExcelVisibleDrawingAnchor cells, OfficeLength width, OfficeLength height, double x, double y) =
                    MeasureImage(image, isAbsolute ? null : filter.HiddenCells, filter.DefaultRowsHidden, cellSizes.Value);
                if (cells.IsHidden) {
                    filter.HiddenDrawings++;
                    continue;
                }
                if (image.HasBrokenAnchor) {
                    AddWarning(options, sheetName, "worksheet-image",
                        $"Worksheet image '{image.Name}' was not exported because {ExcelDrawingAnchorGeometry.BrokenAnchorReason}.", OfficeConversionLossKind.Omission);
                    continue;
                }
                int row = cells.Row, column = cells.Column;
                (double X, double Y)? absolute = null;
                if (image.TryGetAbsoluteAnchorBounds(out var left, out var top, out _, out _)) {
                    double limit = PixelsToPoints(ExcelImageExportLimits.MaximumAnchorOffsetPixels);
                    absolute = (Math.Max(-limit, Math.Min(limit, left.ToPoints())), Math.Max(-limit, Math.Min(limit, top.ToPoints())));
                    (row, column, x, y) = geometry.AbsoluteOrigin(absolute.Value.X, absolute.Value.Y);
                }
                if (!filter.Exports(row, column)) continue;
                string cell = ExcelA1.CellReference(row, column);
                string contentType = image.ContentType;
                if (!image.TryReadBytes(budget.RemainingBytes, out byte[] bytes)) {
                    AddWarning(options, sheetName, "worksheet-image",
                        $"Worksheet image at {cell} could not be read within the remaining image budget.", OfficeConversionLossKind.Omission);
                    continue;
                }
                byte[]? vectorBytes = null;
                // An SVG picture or a Windows metafile is drawn as vectors; one the PDF writer cannot draw exports its raster fallback.
                if (OfficeImageInfo.FromContentType(contentType) is OfficeImageFormat.Svg or OfficeImageFormat.Emf or OfficeImageFormat.Wmf) {
                    string? svgReason = "the image part is empty.";
                    if (bytes.Length > 0 && PdfCore.PdfDocument.TryPrepareImageKeepingSvg(bytes, default, out byte[] svg, out _, out svgReason)) {
                        vectorBytes = svg;
                    } else if (image.TryGetRasterFallback(out byte[] fallback, out string fallbackType, budget.RemainingBytes)) {
                        bytes = fallback;
                        contentType = fallbackType;
                        AddWarning(
                            options,
                            sheetName,
                            OfficeDiagnosticCodes.SvgImageRasterFallback,
                            $"Worksheet SVG image anchored at {cell} could not be drawn as vectors, so its stored raster fallback was exported. {svgReason}");
                    }
                }

                if (vectorBytes == null && !IsPdfSupportedImageContentType(contentType)) {
                    AddWarning(
                        options,
                        sheetName,
                        "worksheet-image",
                        $"Worksheet image anchored at {cell} was not exported because content type '{contentType}' is not supported by the first-party PDF image writer.",
                        OfficeConversionLossKind.Omission);
                    continue;
                }

                if (bytes.Length == 0 || width <= OfficeLength.Zero || height <= OfficeLength.Zero) {
                    AddWarning(
                        options,
                        sheetName,
                        "worksheet-image",
                        $"Worksheet image anchored at {cell} was not exported because it has empty image bytes or non-positive dimensions.",
                        OfficeConversionLossKind.Omission);
                    continue;
                }

                byte[] preparedBytes = vectorBytes ?? Array.Empty<byte>();
                string? unsupportedReason = null;
                if (vectorBytes == null && !TryPreparePdfImageBytes(bytes, contentType, out preparedBytes, out unsupportedReason)) {
                    AddWarning(
                        options,
                        sheetName,
                        "worksheet-image",
                        $"Worksheet image anchored at {cell} was not exported because the first-party PDF image writer cannot export the image bytes. {unsupportedReason}",
                        OfficeConversionLossKind.Omission);
                    continue;
                }

                long size = Math.Max(bytes.LongLength, preparedBytes.LongLength);
                if (size > budget.RemainingBytes) {
                    AddWarning(options, sheetName, "worksheet-image",
                        $"Prepared worksheet image at {cell} exceeded the remaining image budget.", OfficeConversionLossKind.Omission);
                    continue;
                }
                budget.Consume(size);
                string? alternativeText = string.IsNullOrWhiteSpace(image.AltText)
                    ? string.IsNullOrWhiteSpace(image.AltTextTitle) ? null : image.AltTextTitle
                    : image.AltText;
                images.Add(new WorksheetImageExportData(
                    preparedBytes,
                    width.ToPoints(),
                    height.ToPoints(),
                    cell,
                    row, column, x, y,
                    image.Rotation,
                    image.HorizontalFlip,
                    image.VerticalFlip,
                    alternativeText,
                    ReadWorksheetImageCrop(image, options, sheetName),
                    ReadWorksheetImageLink(image, options, sheetName)) { Absolute = absolute, Order = image.DrawingOrder, Source = image });
            }

            foreach (ExcelObjectPreview preview in workbookSheet.GetObjectPreviews()) {
                options.CancellationToken.ThrowIfCancellationRequested();
                ExcelVisibleDrawingAnchor cells = preview.ReadCellAnchor(filter.HiddenCells, filter.DefaultRowsHidden);
                if (cells.IsHidden) {
                    filter.HiddenDrawings++;
                    continue;
                }
                if (!filter.Exports(cells.Row, cells.Column)) continue;
                string cell = ExcelA1.CellReference(cells.Row, cells.Column);
                byte[] prepared = Array.Empty<byte>();
                string? reason = "it could not be read within the remaining image budget.";
                if (!preview.TryReadBytes(budget.RemainingBytes, out byte[] bytes)
                    || !(OfficeImageInfo.FromContentType(preview.ContentType) is OfficeImageFormat.Svg or OfficeImageFormat.Emf or OfficeImageFormat.Wmf
                        ? PdfCore.PdfDocument.TryPrepareImageKeepingSvg(bytes, default, out prepared, out _, out reason)
                        : TryPreparePdfImageBytes(bytes, preview.ContentType, out prepared, out reason))
                    || Math.Max(bytes.LongLength, prepared.LongLength) > budget.RemainingBytes) {
                    AddWarning(options, sheetName, OfficeDiagnosticCodes.EmbeddedObjectsOmitted,
                        $"The picture of the embedded object at {cell} is not drawn in the PDF: {reason}", OfficeConversionLossKind.Omission);
                    continue;
                }
                budget.Consume(Math.Max(bytes.LongLength, prepared.LongLength));
                // Hidden cells can be part of the PDF, so the size is set in MeasureObjectPictures.
                images.Add(new WorksheetImageExportData(prepared, cells.Width.ToPoints(), cells.Height.ToPoints(), cell, cells.Row, cells.Column,
                    cells.OffsetX.ToPoints(), cells.OffsetY.ToPoints(), 0D, false, false, null, preview.Crop.HasCrop ? preview.Crop : null, null) { ObjectCells = cells });
            }

            return images;
        }

        // Like the Word and PowerPoint converters, pictures carry absolute link targets; a relative one is reported and omitted.
        private static string? ReadWorksheetImageLink(ExcelImage image, ExcelPdfExportOptions options, string sheetName) {
            Uri? link = image.Hyperlink;
            if (link == null) return null;
            if (link.IsAbsoluteUri) return link.AbsoluteUri;
            AddWarning(
                options,
                sheetName,
                "worksheet-image",
                $"Worksheet image anchored at {ExcelA1.CellReference(image.RowIndex, image.ColumnIndex)} has a relative hyperlink target, so its PDF link was omitted.",
                OfficeConversionLossKind.Omission);
            return null;
        }

        // DrawingML crop ratios are fractions of the source; outsets or a collapsed rectangle fit the whole image instead.
        private static global::OfficeIMO.OfficeImageSourceCrop? ReadWorksheetImageCrop(ExcelImage image, ExcelPdfExportOptions options, string sheetName) {
            double left = image.Crop.Left, top = image.Crop.Top, right = image.Crop.Right, bottom = image.Crop.Bottom;
            if (left == 0D && top == 0D && right == 0D && bottom == 0D) return null;
            if (left >= 0D && top >= 0D && right >= 0D && bottom >= 0D && left + right < 1D && top + bottom < 1D) {
                return new global::OfficeIMO.OfficeImageSourceCrop(left, top, right, bottom);
            }

            AddWarning(
                options,
                sheetName,
                "worksheet-image",
                $"Worksheet image anchored at {ExcelA1.CellReference(image.RowIndex, image.ColumnIndex)} uses crop outsets or a collapsed crop rectangle; the whole image is fitted to its frame.",
                OfficeConversionLossKind.Approximation);
            return null;
        }

        private static IReadOnlyList<WorksheetChartExportData> ReadWorksheetCharts(ExcelSheet? workbookSheet, ExcelPdfExportOptions options, string sheetName,
            Lazy<ExcelWorksheetGeometryIndex>? cellSizes) {
            if (!options.Uses(ExcelPdfWorksheetFeatures.Charts) || workbookSheet == null) {
                return Array.Empty<WorksheetChartExportData>();
            }

            AddWorksheetSmartArtWarnings(workbookSheet, options, sheetName);
            var charts = new List<WorksheetChartExportData>();
            foreach (ExcelChart chart in workbookSheet.DrawnCharts) {
                if (!chart.TryGetSnapshot(cellSizes!.Value, options.ChartRendering.Fidelity, out ExcelChartInfo snapshot)) {
                    AddWarning(
                        options,
                        sheetName,
                        "worksheet-chart",
                        $"Worksheet chart '{chart.Name}' was not exported because its chart data could not be read into a first-party PDF snapshot.",
                        OfficeConversionLossKind.Omission);
                    continue;
                }

                foreach (var diagnostic in snapshot.Diagnostics.Where(diagnostic =>
                    diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartBubbleNegativeSizesUnsupported ||
                    diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartBubbleSettingsApproximated ||
                    diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation)) {
                    AddWarning(options, sheetName, diagnostic.Code, diagnostic.Message, diagnostic.LossKind);
                }

                if (!HasRenderableChartData(snapshot)) {
                    AddWarning(
                        options,
                        sheetName,
                        "worksheet-chart",
                        $"Worksheet chart '{GetChartDisplayName(snapshot)}' was not exported because it does not contain renderable chart categories and series.",
                        OfficeConversionLossKind.Omission);
                } else if (IsSupportedChartSnapshot(snapshot, out string? unsupportedReason, out List<(string Code, string Message)> approximationWarnings)) {
                    if (OfficeChartDrawingRenderer.LosesView(snapshot.Layout, options.ChartRendering.Layout))
                        approximationWarnings.Add((OfficeDiagnosticCodes.ChartFlattened, OfficeChartDrawingRenderer.ReplacedViewNotice));
                    charts.Add(new WorksheetChartExportData(snapshot) { Source = chart, Order = chart.DrawingOrder, GroupMember = chart.GroupMember });
                    IReadOnlyList<string> undrawn = chart.GetUndrawnWords();
                    if (undrawn.Count > 0) AddWarning(options, sheetName, "worksheet-chart",
                        $"{undrawn.Count.ToString(CultureInfo.InvariantCulture)} custom label(s) or text box(es) of worksheet chart '{GetChartDisplayName(snapshot)}' are not drawn in the PDF.",
                        OfficeConversionLossKind.Omission);
                    foreach (var approximationWarning in approximationWarnings) {
                        AddWarning(
                            options,
                            sheetName,
                            approximationWarning.Code,
                            $"Worksheet chart '{GetChartDisplayName(snapshot)}' was exported with an explicit approximation: {approximationWarning.Message}");
                    }
                } else {
                    AddWarning(
                        options,
                        sheetName,
                        "worksheet-chart",
                        $"Worksheet chart '{GetChartDisplayName(snapshot)}' was not exported because {unsupportedReason}",
                        OfficeConversionLossKind.Omission);
                }
            }

            return charts
                .OrderBy(chart => chart.Snapshot.RowIndex)
                .ThenBy(chart => chart.Snapshot.ColumnIndex)
                .ToList();
        }

        // SmartArt is drawn from the drawing Office stored in the file, with the other drawing objects.
        private static bool DrawsWorksheetSmartArt(ExcelPdfExportOptions options) =>
            options.Uses(ExcelPdfWorksheetFeatures.Images) && options.WorksheetLayout == ExcelPdfWorksheetLayoutMode.WorksheetCanvas;

        // Report each diagram that is not drawn rather than dropping it silently.
        private static void AddWorksheetSmartArtWarnings(ExcelSheet workbookSheet, ExcelPdfExportOptions options, string sheetName) {
            foreach (string? name in workbookSheet.GetUndrawnSmartArtNames(DrawsWorksheetSmartArt(options))) {
                AddWarning(
                    options,
                    sheetName,
                    "worksheet-smart-art",
                    $"Worksheet SmartArt diagram '{(string.IsNullOrWhiteSpace(name) ? "SmartArt" : name)}' was not exported because worksheet SmartArt has no first-party PDF renderer.",
                    OfficeConversionLossKind.Omission);
            }
        }

        private static bool IsSupportedChartSnapshot(
            ExcelChartInfo snapshot,
            out string? unsupportedReason,
            out List<(string Code, string Message)> approximationWarnings) {
            unsupportedReason = null;
            approximationWarnings = new List<(string Code, string Message)>();
            if (!TryMapChartKind(snapshot.ChartType, out _)) {
                unsupportedReason = $"chart type '{snapshot.ChartType}' is not supported by the first-party PDF chart renderer.";
                return false;
            }
            // Stock charts, and 3-D and surface charts whose view could not be read, are drawn as flat projections; say what is left out.
            if (!ExcelRangeImageRenderer.IsDrawnWithDepth(snapshot) && ExcelRangeImageRenderer.TryMapChartKind(snapshot.ChartType, out _, out string? projection) &&
                !string.IsNullOrWhiteSpace(projection)) {
                approximationWarnings.Add((ExcelRangeImageRenderer.IsFlatChartProjection(snapshot.ChartType) ? OfficeDiagnosticCodes.ChartFlattened : OfficeDiagnosticCodes.ChartApproximation, projection!));
            }

            bool hasMixedSeries = snapshot.SourceData.Series.Any(series =>
                series.ChartType.HasValue && series.ChartType.Value != snapshot.ChartType);
            if (hasMixedSeries &&
                !ExcelRangeImageRenderer.TryMapSeriesRenderKind(snapshot.ChartType, out _, out _)) {
                unsupportedReason =
                    $"combo-chart base type '{snapshot.ChartType}' is not supported by the shared Cartesian combo-chart renderer.";
                return false;
            }

            foreach (ExcelChartSeries series in snapshot.SourceData.Series) {
                OfficeChartType effectiveType = series.ChartType ?? snapshot.ChartType;
                if (effectiveType == snapshot.ChartType) {
                    continue;
                }

                if (!ExcelRangeImageRenderer.TryMapCompatibleComboSeriesRenderKind(
                        snapshot.ChartType,
                        effectiveType,
                        out _,
                        out string? approximation,
                        out string? incompatibility)) {
                    unsupportedReason = $"combo-chart series '{series.Name}' uses chart type '{effectiveType}': {incompatibility}";
                    return false;
                }

                if (!string.IsNullOrWhiteSpace(approximation)) {
                    approximationWarnings.Add((ExcelRangeImageRenderer.IsFlatChartProjection(effectiveType) ? OfficeDiagnosticCodes.ChartFlattened : OfficeDiagnosticCodes.ChartApproximation, $"series '{series.Name}' ({effectiveType}): {approximation}"));
                }
            }

            return true;
        }

        private static bool HasRenderableChartData(ExcelChartInfo snapshot) {
            return snapshot.SourceData.Categories.Count > 0 && snapshot.SourceData.Series.Count > 0;
        }

        private static string GetChartDisplayName(ExcelChartInfo snapshot) {
            if (!string.IsNullOrWhiteSpace(snapshot.Title)) {
                return snapshot.Title!;
            }

            return string.IsNullOrWhiteSpace(snapshot.Name) ? snapshot.ChartType.ToString() : snapshot.Name;
        }

        private static void AddWarning(ExcelPdfExportOptions options, string sheetName, string feature, string message, OfficeConversionLossKind lossKind = OfficeConversionLossKind.Approximation) {
            var warning = new ExcelPdfExportWarning(sheetName, feature, message, lossKind);
            options.Warnings.Add(warning);
            options.Report.Add(warning.ToConversionWarning());
        }

        private static bool IsPdfSupportedImageContentType(string contentType) {
            return OfficeImagePdfCompatibility.IsSupportedContentType(contentType);
        }

        private static bool TryPreparePdfImageBytes(
            byte[] bytes,
            string contentType,
            out byte[] preparedBytes,
            out string? unsupportedReason) {
            preparedBytes = Array.Empty<byte>();
            unsupportedReason = null;
            if (!OfficeImagePdfCompatibility.TryValidateDeclaredContentType(bytes, contentType, out _, out unsupportedReason)) {
                return false;
            }

            return PdfCore.PdfDocument.TryPrepareImageBytes(
                bytes,
                out preparedBytes,
                out _,
                out _,
                out unsupportedReason);
        }

        private static double PixelsToPoints(int pixels) {
            return pixels * 72D / 96D;
        }

    }
}
