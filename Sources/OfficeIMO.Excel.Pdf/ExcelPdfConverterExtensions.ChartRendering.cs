using System.Globalization;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static readonly OfficeChartLayout DefaultExcelPdfChartLayout = new OfficeChartLayout() {
            SeriesLegendWidthRatio = 0.0001D,
            CategoryLegendWidthRatio = 0.0001D
        };

        private static void AddWorksheetChart(PdfCore.PdfContentBuilder item, WorksheetChartExportData chart, string sheetName, ExcelPdfExportOptions options) {
            ExcelChartInfo snapshot = chart.Snapshot;
            if (string.IsNullOrWhiteSpace(snapshot.Title) && !string.IsNullOrWhiteSpace(snapshot.Name)) {
                item.H2(snapshot.Name, global::OfficeIMO.OfficeAlignment.Left, global::OfficeIMO.OfficeColor.FromRgb(31, 78, 121));
            }

            bool useStyledRadialLegend = HasStyledRadialPoints(snapshot);
            OfficeDrawing drawing = RenderChart(options, sheetName, snapshot,
                CreateOfficeChartSnapshotCore(snapshot, options, preserveWorksheetLegend: useStyledRadialLegend));
            item.Drawing(drawing, global::OfficeIMO.OfficeAlignment.Left, spacingBefore: global::OfficeIMO.OfficeLength.Points(2D), spacingAfter: global::OfficeIMO.OfficeLength.Points(6D));
            // The shared chart legend renders point fill, no-fill, hatch, and outline. A table cell
            // can only reproduce a solid fill, so keep the data table uncolored for styled radial charts.
            item.Table(CreateChartLegendRows(snapshot, options.Culture ?? CultureInfo.InvariantCulture), new PdfCore.PdfTableOptions {
                Alignment = global::OfficeIMO.OfficeAlignment.Left,
                Style = CreateChartLegendStyle(useStyledRadialLegend ? 0 : GetChartLegendColorCount(snapshot), options.ChartRendering.Style)
            });
        }

        // Draws a worksheet chart and reports what the renderer approximates and any drawing quality issues.
        private static OfficeDrawing RenderChart(ExcelPdfExportOptions options, string sheetName, ExcelChartInfo snapshot,
            OfficeChartSnapshot chart, bool report = true) {
            var diagnostics = new List<OfficeDiagnostic>();
            OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(chart,
                new OfficeChartRenderOptions { ExpandToMinimumCanvas = options.ChartRendering.ExpandToMinimumCanvas, Culture = options.Culture }, diagnostics);
            if (!report) return drawing;
            foreach (OfficeDiagnostic diagnostic in diagnostics)
                AddWarning(options, sheetName, diagnostic.Code, diagnostic.Message, diagnostic.LossKind);
            AddChartQualityWarning(options, sheetName, snapshot, OfficeDrawingQualityAnalyzer.Analyze(drawing));
            return drawing;
        }

        private static void AddChartQualityWarning(ExcelPdfExportOptions options, string sheetName, ExcelChartInfo snapshot, OfficeDrawingQualityReport qualityReport) {
            if (!qualityReport.HasIssues) {
                return;
            }

            AddWarning(
                options,
                sheetName,
                "chart-quality",
                "Exported worksheet chart '" + (string.IsNullOrWhiteSpace(snapshot.Title) ? snapshot.Name : snapshot.Title) + "' with shared drawing quality warnings: " + FormatQualityIssues(qualityReport));
        }

        private static string FormatQualityIssues(OfficeDrawingQualityReport qualityReport) {
            return string.Join("; ", qualityReport.Issues.Select(issue => issue.ToString()));
        }

        private static OfficeChartSnapshot CreateOfficeChartSnapshot(ExcelChartInfo snapshot, ExcelPdfExportOptions options) {
            return CreateOfficeChartSnapshotCore(snapshot, options, preserveWorksheetLegend: false);
        }

        private static OfficeChartSnapshot CreateOfficeChartSnapshotCore(ExcelChartInfo snapshot, ExcelPdfExportOptions options, bool preserveWorksheetLegend) {
            if (!TryMapChartKind(snapshot.ChartType, out OfficeChartType chartKind)) {
                throw new NotSupportedException("Excel chart type '" + snapshot.ChartType + "' is not supported by the shared OfficeIMO chart renderer.");
            }

            var series = snapshot.SourceData.Series
                .Select(item => CreateOfficeChartSeries(item, snapshot.ChartType, chartKind, options.ChartRendering.Style != null))
                .ToList();
            var data = new OfficeChartData(snapshot.SourceData.Categories, series);
            return new OfficeChartSnapshot(chartKind, data) {
                Name = snapshot.Name,
                Title = snapshot.Title,
                Width = snapshot.Width,
                Height = snapshot.Height,
                Style = options.ChartRendering.Style ?? snapshot.Style,
                Layout = options.ChartRendering.Layout ?? (preserveWorksheetLegend || chartKind is OfficeChartType.Pie or OfficeChartType.Doughnut
                    ? snapshot.Layout ?? new OfficeChartLayout()
                    : WithNativeCategoryGeometry(DefaultExcelPdfChartLayout, snapshot.Layout)),
                BubbleScalePercent = snapshot.BubbleScalePercent,
                BubbleSizeMode = snapshot.BubbleSizeMode,
                RadialLayout = snapshot.RadialLayout
            };
        }

        // The PDF chart keeps its worksheet legend table, but bar spacing, point placement and
        // high-low lines still come from the native chart.
        private static OfficeChartLayout WithNativeCategoryGeometry(OfficeChartLayout layout, OfficeChartLayout? native) =>
            native == null ? layout : layout with {
                BarGapWidthPercent = native.BarGapWidthPercent,
                BarOverlapPercent = native.BarOverlapPercent,
                CategoryPointsOnTickMarks = native.CategoryPointsOnTickMarks,
                ShowHighLowLines = native.ShowHighLowLines,
                HighLowLineColor = native.HighLowLineColor,
                HighLowLineWidth = native.HighLowLineWidth,
                PlotDetails = native.PlotDetails
            };

        private static OfficeSeries CreateOfficeChartSeries(ExcelChartSeries series, OfficeChartType defaultType, OfficeChartType defaultKind,
            bool callerPalette = false) {
            if (defaultType == OfficeChartType.Bubble) return ExcelRangeImageRenderer.CreateBubbleChartSeries(series, callerPalette);
            OfficeChartType effectiveType = series.ChartType ?? defaultType;
            OfficeChartType? renderKind = null;
            if (effectiveType != defaultType) {
                if (!ExcelRangeImageRenderer.TryMapCompatibleComboSeriesRenderKind(
                        defaultType,
                        effectiveType,
                        out OfficeChartType mappedKind,
                        out _,
                        out string? unsupportedReason)) {
                    throw new NotSupportedException(
                        "Excel combo-chart series '" + series.Name + "' uses chart type '" + effectiveType + "': " + unsupportedReason);
                }

                renderKind = mappedKind == defaultKind ? null : mappedKind;
            }

            return new OfficeSeries(series.Name, series.Values) {
                XValues = series.XValues,
                Color = callerPalette && series.HasAutomaticColor ? null : ExcelRangeImageRenderer.ResolveArgb(series.SeriesColorArgb),
                PointColors = ExcelRangeImageRenderer.ResolvePointColors(series.PointColorArgb),
                ShowMarkers = series.ShowMarkers,
                ConnectLine = series.ConnectLine,
                MarkerSize = series.MarkerSize,
                MarkerShape = series.MarkerShape,
                MarkerOutlineColor = ExcelRangeImageRenderer.ResolveArgb(series.MarkerOutlineColorArgb),
                MarkerOutlineWidth = series.MarkerOutlineWidth,
                StrokeWidth = series.SeriesLineWidth,
                StrokeDashStyle = series.SeriesLineDashStyle,
                ChartType = renderKind,
                AxisGroup = series.AxisGroup,
                SeriesStyle = series.SeriesStyle,
                PointStyles = series.PointStyles,
                PointExplosions = series.PointExplosions,
                Trendline = series.Trendline
            }.WithErrorBars(series.ErrorBars).WithLineDetails(series.LineDetails);
        }

        private static bool TryMapChartKind(OfficeChartType type, out OfficeChartType kind) {
            switch (type) {
                case OfficeChartType.ColumnClustered:
                case OfficeChartType.Column3DClustered:
                    kind = OfficeChartType.ColumnClustered;
                    return true;
                case OfficeChartType.ColumnStacked:
                case OfficeChartType.Column3DStacked:
                    kind = OfficeChartType.ColumnStacked;
                    return true;
                case OfficeChartType.ColumnStacked100:
                case OfficeChartType.Column3DStacked100:
                    kind = OfficeChartType.ColumnStacked100;
                    return true;
                case OfficeChartType.BarClustered:
                case OfficeChartType.Bar3DClustered:
                    kind = OfficeChartType.BarClustered;
                    return true;
                case OfficeChartType.BarStacked:
                case OfficeChartType.Bar3DStacked:
                    kind = OfficeChartType.BarStacked;
                    return true;
                case OfficeChartType.BarStacked100:
                case OfficeChartType.Bar3DStacked100:
                    kind = OfficeChartType.BarStacked100;
                    return true;
                case OfficeChartType.Line:
                case OfficeChartType.Line3D:
                    kind = OfficeChartType.Line;
                    return true;
                case OfficeChartType.LineStacked:
                    kind = OfficeChartType.LineStacked;
                    return true;
                case OfficeChartType.LineStacked100:
                    kind = OfficeChartType.LineStacked100;
                    return true;
                case OfficeChartType.Area:
                case OfficeChartType.Area3D:
                    kind = OfficeChartType.Area;
                    return true;
                case OfficeChartType.AreaStacked:
                case OfficeChartType.Area3DStacked:
                    kind = OfficeChartType.AreaStacked;
                    return true;
                case OfficeChartType.AreaStacked100:
                case OfficeChartType.Area3DStacked100:
                    kind = OfficeChartType.AreaStacked100;
                    return true;
                case OfficeChartType.Bubble:
                    kind = OfficeChartType.Bubble;
                    return true;
                case OfficeChartType.Scatter:
                    kind = OfficeChartType.Scatter;
                    return true;
                case OfficeChartType.Radar:
                    kind = OfficeChartType.Radar;
                    return true;
                case OfficeChartType.Pie:
                case OfficeChartType.Pie3D:
                case OfficeChartType.PieOfPie:
                case OfficeChartType.BarOfPie:
                    kind = OfficeChartType.Pie;
                    return true;
                case OfficeChartType.Doughnut:
                    kind = OfficeChartType.Doughnut;
                    return true;
                case OfficeChartType.Stock:
                case OfficeChartType.Surface:
                case OfficeChartType.SurfaceWireframe:
                case OfficeChartType.SurfaceContour:
                case OfficeChartType.SurfaceContourWireframe:
                    kind = OfficeChartType.Line;
                    return true;
                default:
                    kind = default;
                    return false;
            }
        }

        private static string[][] CreateChartLegendRows(ExcelChartInfo snapshot, CultureInfo culture) {
            if (IsPieLikeChart(snapshot.ChartType)) {
                return CreatePieChartLegendRows(snapshot, culture);
            }

            var rows = new List<string[]> {
                new[] { "Series", "Values" }
            };

            // A comma that marks decimals cannot also separate the values.
            string separator = culture.NumberFormat.NumberDecimalSeparator == "," ? "; " : ", ";
            foreach (ExcelChartSeries series in snapshot.SourceData.Series) {
                rows.Add(new[] {
                    series.Name,
                    string.Join(separator, series.Values.Select(value => value.ToString("0.##", culture)))
                });
            }

            return rows.ToArray();
        }

        private static string[][] CreatePieChartLegendRows(ExcelChartInfo snapshot, CultureInfo culture) {
            var rows = new List<string[]> {
                new[] { "Category", "Value" }
            };

            IReadOnlyList<string> categories = snapshot.SourceData.Categories;
            IReadOnlyList<ExcelChartSeries> series = snapshot.SourceData.Series;
            ExcelChartSeries? values = series.Count > 0 ? series[0] : null;
            for (int i = 0; i < categories.Count; i++) {
                string category = string.IsNullOrWhiteSpace(categories[i])
                    ? "Slice " + (i + 1).ToString(CultureInfo.InvariantCulture)
                    : categories[i];
                rows.Add(new[] {
                    category,
                    values == null ? string.Empty : GetSeriesValue(values, i).ToString("0.##", culture)
                });
            }

            return rows.ToArray();
        }

        private static int GetChartLegendColorCount(ExcelChartInfo snapshot) {
            if (IsPieLikeChart(snapshot.ChartType)) {
                return snapshot.SourceData.Categories.Count;
            }

            return snapshot.SourceData.Series.Count;
        }

        private static bool HasStyledRadialPoints(ExcelChartInfo snapshot) {
            if (!IsPieLikeChart(snapshot.ChartType)) return false;
            return snapshot.SourceData.Series.Any(series =>
                series.PointStyles?.Any(style => style != null) == true ||
                series.PointColorArgb?.Any(color => !string.IsNullOrWhiteSpace(color)) == true);
        }

        private static PdfCore.PdfTableStyle CreateChartLegendStyle(int colorCount, OfficeChartStyle? chartStyle) {
            var style = new PdfCore.PdfTableStyle {
                HeaderRowCount = 1,
                FontSize = global::OfficeIMO.OfficeLength.Points(8.5D),
                HeaderFontSize = global::OfficeIMO.OfficeLength.Points(8.5D),
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(4D),
                CellPaddingRight = global::OfficeIMO.OfficeLength.Points(4D),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2D),
                CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2D),
                BorderColor = global::OfficeIMO.OfficeColor.FromRgb(203, 213, 225),
                HeaderFill = global::OfficeIMO.OfficeColor.FromRgb(239, 246, 255),
                ColumnWidthWeights = new List<double> { 0.7D, 1.3D },
                AutoFitColumns = false,
                MaxWidth = global::OfficeIMO.OfficeLength.Points(300D),
                SpacingAfter = global::OfficeIMO.OfficeLength.Points(6D)
            };

            var fills = new Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>();
            OfficeChartStyle paletteStyle = chartStyle ?? OfficeChartStyle.Default;
            for (int i = 0; i < colorCount; i++) {
                fills[(i + 1, 0)] = paletteStyle.GetSeriesColor(i);
            }
            style.CellFills = fills;
            return style;
        }

        private static bool IsPieLikeChart(OfficeChartType type) {
            return type == OfficeChartType.Pie
                   || type == OfficeChartType.Pie3D
                   || type == OfficeChartType.PieOfPie
                   || type == OfficeChartType.BarOfPie
                   || type == OfficeChartType.Doughnut;
        }

        private static double GetSeriesValue(ExcelChartSeries series, int index) {
            double value = index >= 0 && index < series.Values.Count ? series.Values[index] : 0D;
            return double.IsNaN(value) || double.IsInfinity(value) ? 0D : value;
        }
    }
}
