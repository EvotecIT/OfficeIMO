using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    internal readonly struct ExcelRasterRenderState {
        internal ExcelRasterRenderState(
            double scale,
            OfficeRasterEncodingOptions encodingOptions) {
            Scale = scale;
            EncodingOptions = encodingOptions?.Clone() ??
                throw new ArgumentNullException(nameof(encodingOptions));
        }

        internal double Scale { get; }
        internal OfficeRasterEncodingOptions EncodingOptions { get; }

        internal static ExcelRasterRenderState FromPlan(OfficeRasterExportPlan plan) =>
            new ExcelRasterRenderState(plan.Limit.Scale, plan.CreateEncodingOptions());
    }

    internal static partial class ExcelRangeImageRenderer {
        /// <summary>Adds the options that keep a large worksheet readable to the warning about its smaller scale.</summary>
        internal static OfficeDiagnostic DescribeReducedSheet(OfficeDiagnostic reduced) =>
            AddAdvice(reduced, " To keep the text readable, export a smaller Range, split the sheet at manual page breaks with PageBreaks, or use SVG.");

        /// <summary>Adds what helps when the paper itself, whatever is on it, is larger than the image can be.</summary>
        internal static OfficeDiagnostic DescribeReducedPage(OfficeDiagnostic reduced) =>
            AddAdvice(reduced, " The paper size sets the size of the page. To keep the detail, choose a smaller paper size or use SVG.");

        private static OfficeDiagnostic AddAdvice(OfficeDiagnostic reduced, string advice) =>
            OfficeImageExportDiagnostics.Create(reduced.Severity, reduced.Code, reduced.Message + advice, reduced.Location, reduced.LossKind);

        internal static OfficeImageExportResult Render(
            ExcelRangeVisualInfo snapshot,
            OfficeImageExportFormat format,
            ExcelImageExportOptions options,
            CancellationToken cancellationToken = default) =>
            Render(
                snapshot,
                format,
                options,
                format,
                true,
                out _,
                cancellationToken);

        internal static OfficeImageExportResult Render(
            ExcelRangeVisualInfo snapshot,
            OfficeImageExportFormat format,
            ExcelImageExportOptions options,
            OfficeImageExportFormat rasterPlanningFormat,
            bool finalOutput,
            out ExcelRasterRenderState rasterState,
            CancellationToken cancellationToken = default,
            OfficeImageExportEncodingBudget? encodingBudget = null,
            long? maximumSvgUtf8Bytes = null,
            bool embedSvgFonts = true) {
            ExcelRasterRenderState resolvedState = default;
            OfficeImageExportEncodingBudget? resolvedEncodingBudget = encodingBudget;
            if (format == OfficeImageExportFormat.Svg &&
                finalOutput &&
                resolvedEncodingBudget == null &&
                !maximumSvgUtf8Bytes.HasValue) {
                resolvedEncodingBudget = new OfficeImageExportEncodingBudget(options.MaxOutputBytes);
            }
            OfficeImageExportResult result = OfficeImageExportExecutionScope.Run(
                options,
                cancellationToken,
                token => RenderCore(snapshot, format, options, rasterPlanningFormat, finalOutput, out resolvedState, token, resolvedEncodingBudget, maximumSvgUtf8Bytes, embedSvgFonts));
            rasterState = resolvedState;
            return result;
        }

        private static OfficeImageExportResult RenderCore(
            ExcelRangeVisualInfo snapshot,
            OfficeImageExportFormat format,
            ExcelImageExportOptions options,
            OfficeImageExportFormat rasterPlanningFormat,
            bool finalOutput,
            out ExcelRasterRenderState rasterState,
            CancellationToken cancellationToken,
            OfficeImageExportEncodingBudget? encodingBudget,
            long? maximumSvgUtf8Bytes,
            bool embedSvgFonts) {
            cancellationToken.ThrowIfCancellationRequested();
            List<OfficeDiagnostic> diagnostics = new List<OfficeDiagnostic>(snapshot.Diagnostics);
            if (format == OfficeImageExportFormat.Svg) {
                ExcelImageExportOptions svgOptions = options.Clone();
                svgOptions.Scale = options.GetEffectiveScale(snapshot.Width, snapshot.Height);
                rasterState = new ExcelRasterRenderState(svgOptions.Scale, svgOptions.RasterEncoding);
                byte[] svgBytes;
                if (encodingBudget != null) {
                    svgBytes = encodingBudget.EncodeWithinRemainingBudget(
                        remaining => EncodeSvgWithinLimit(
                            RenderSvg(snapshot, svgOptions, diagnostics, cancellationToken, remaining, embedSvgFonts),
                            remaining),
                        cancellationToken);
                } else {
                    string svg = RenderSvg(snapshot, svgOptions, diagnostics, cancellationToken, maximumSvgUtf8Bytes, embedSvgFonts);
                    cancellationToken.ThrowIfCancellationRequested();
                    svgBytes = maximumSvgUtf8Bytes.HasValue
                        ? EncodeSvgWithinLimit(svg, maximumSvgUtf8Bytes.Value)
                        : Encoding.UTF8.GetBytes(svg);
                }
                var svgResult = new OfficeImageExportResult(format, ScaledWidth(snapshot, svgOptions), ScaledHeight(snapshot, svgOptions), svgBytes, snapshot.SheetName, snapshot.SheetName + "!" + snapshot.Range, diagnostics.AsReadOnly());
                return finalOutput ? options.EnsureAccepted(svgResult) : svgResult;
            }
            if (!rasterPlanningFormat.IsRaster()) {
                throw new ArgumentException("A raster planning format is required.", nameof(rasterPlanningFormat));
            }

            string source = snapshot.SheetName + "!" + snapshot.Range;
            OfficeRasterExportPlan plan = OfficeRasterExportPlanner.Resolve(
                snapshot.Width,
                snapshot.Height,
                rasterPlanningFormat,
                options,
                source);
            rasterState = ExcelRasterRenderState.FromPlan(plan);
            if (plan.Diagnostic != null) {
                diagnostics.Add(DescribeReducedSheet(plan.Diagnostic));
            }
            ExcelImageExportOptions renderOptions = options.Clone();
            renderOptions.Scale = rasterState.Scale;
            OfficeRasterImage image = RenderRaster(snapshot, renderOptions, diagnostics, cancellationToken);
            byte[] bytes = finalOutput && encodingBudget != null
                ? OfficeRasterImageEncoder.Encode(
                    image,
                    format,
                    rasterState.EncodingOptions,
                    encodingBudget,
                    cancellationToken)
                : OfficeRasterImageEncoder.Encode(
                    image,
                    format,
                    rasterState.EncodingOptions,
                    ResolveEncodingByteCeiling(options),
                    cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            var result = new OfficeImageExportResult(format, image.Width, image.Height, bytes, snapshot.SheetName, source, diagnostics.AsReadOnly());
            return finalOutput ? options.EnsureAccepted(result) : result;
        }

        internal static long ResolveEncodingByteCeiling(ExcelImageExportOptions options) =>
            options.MaxOutputBytes;

        private static byte[] EncodeSvgWithinLimit(string svg, long maximumBytes) {
            long byteCount = Encoding.UTF8.GetByteCount(svg);
            if (byteCount > maximumBytes) {
                throw OfficeImageBatchLimit.Exceeded(
                    nameof(OfficeOutputOptions.MaxOutputBytes),
                    byteCount,
                    maximumBytes);
            }
            return Encoding.UTF8.GetBytes(svg);
        }

        internal static OfficeRasterImage RenderRaster(
            ExcelRangeVisualInfo snapshot,
            ExcelImageExportOptions options,
            List<OfficeDiagnostic>? diagnostics = null,
            CancellationToken cancellationToken = default) {
            int width = ScaledWidth(snapshot, options);
            int height = ScaledHeight(snapshot, options);
            OfficeRasterImage image = new OfficeRasterImage(width, height, options.BackgroundColor);
            OfficeRasterCanvas canvas = new OfficeRasterCanvas(
                image,
                font: null,
                fonts: options.Fonts,
                textShapingProvider: options.TextShapingProvider,
                textShapingLanguage: options.TextShapingLanguage,
                diagnosticSink: diagnostics,
                diagnosticSource: snapshot.SheetName + "!" + snapshot.Range,
                cancellationToken: cancellationToken);
            double scale = options.Scale;
            Dictionary<string, ExcelVisualConditionalDataBar> dataBars = BuildDataBarMap(snapshot.ConditionalDataBars);
            Dictionary<string, ExcelVisualConditionalIcon> conditionalIcons = BuildConditionalIconMap(snapshot.ConditionalIcons);
            Dictionary<string, ExcelVisualCell> cellsByAddress = BuildCellMap(snapshot.Cells);

            foreach (ExcelVisualCell cell in snapshot.Cells) {
                cancellationToken.ThrowIfCancellationRequested();
                if (cell.CoveredByMerge) {
                    continue;
                }

                double x = cell.X * scale;
                double y = cell.Y * scale;
                double w = cell.Width * scale;
                double h = cell.Height * scale;
                DrawRasterCellFill(canvas, cell, snapshot, options, scale, diagnostics);
                if (dataBars.TryGetValue(Key(cell.Row, cell.Column), out ExcelVisualConditionalDataBar? dataBar)) {
                    DrawDataBar(canvas, dataBar, scale);
                }

                if (options.Gridlines is { } gridlineColor) {
                    canvas.DrawRectangle(x, y, w, h, gridlineColor, Math.Max(1D, scale));
                }

                DrawBorders(canvas, cell, scale);
            }

            foreach (ExcelVisualCell cell in snapshot.Cells) {
                cancellationToken.ThrowIfCancellationRequested();
                if (cell.CoveredByMerge) {
                    continue;
                }

                DrawRasterCellText(canvas, cell, snapshot, options, scale, cellsByAddress, dataBars, conditionalIcons, diagnostics);
            }

            RenderRasterConditionalIcons(canvas, snapshot, options);
            RenderRasterSparklines(canvas, snapshot, options);
            RenderRasterCommentIndicators(canvas, snapshot, options);
            RenderRasterDrawingLayers(canvas, snapshot, options, diagnostics, cancellationToken);

            return image;
        }

        /// <summary>Renders a range. A part of a composed page leaves the fonts to the page, which embeds them once.</summary>
        internal static string RenderSvg(
            ExcelRangeVisualInfo snapshot,
            ExcelImageExportOptions options,
            List<OfficeDiagnostic>? diagnostics = null,
            CancellationToken cancellationToken = default,
            long? maximumUtf8Bytes = null,
            bool embedFonts = true) {
            try {
                string svg = RenderSvgCore(snapshot, options, diagnostics, cancellationToken, maximumUtf8Bytes);
                return embedFonts
                    ? OfficeDrawingSvgExporter.EmbedFonts(svg, options.Fonts, options.SvgResourceIdPrefix, maximumUtf8Bytes, cancellationToken)
                    : svg;
            } catch (ArgumentOutOfRangeException) when (maximumUtf8Bytes.HasValue) {
                throw OfficeImageBatchLimit.Exceeded(
                    nameof(OfficeOutputOptions.MaxOutputBytes),
                    maximumUtf8Bytes.Value == long.MaxValue ? long.MaxValue : maximumUtf8Bytes.Value + 1L,
                    maximumUtf8Bytes.Value);
            }
        }

        private static string RenderSvgCore(
            ExcelRangeVisualInfo snapshot,
            ExcelImageExportOptions options,
            List<OfficeDiagnostic>? diagnostics,
            CancellationToken cancellationToken,
            long? maximumUtf8Bytes) {
            cancellationToken.ThrowIfCancellationRequested();
            int width = ScaledWidth(snapshot, options);
            int height = ScaledHeight(snapshot, options);
            double scale = options.Scale;
            var builder = new StringBuilder();
            OfficeSvgUtf8CompositionBudget? budget = maximumUtf8Bytes.HasValue
                ? new OfficeSvgUtf8CompositionBudget(maximumUtf8Bytes.Value)
                : null;
            AppendSvgFragment(builder, budget, fragment => fragment
                .Append("<svg xmlns=\"http://www.w3.org/2000/svg\"")
                .AppendNumberAttribute("width", width)
                .AppendNumberAttribute("height", height)
                .AppendAttribute("viewBox", "0 0 " + Number(width) + " " + Number(height))
                .Append('>'));
            AppendSvgFragment(builder, budget, fragment => {
                var backgroundAttributes = new StringBuilder();
                backgroundAttributes.AppendPaintAttribute("fill", options.BackgroundColor);
                fragment.AppendRectElement(0D, 0D, width, height, backgroundAttributes.ToString());
            });
            var textMeasurer = new OfficeRasterCanvas(new OfficeRasterImage(1, 1), null,
                options.Fonts, options.TextShapingProvider, options.TextShapingLanguage,
                cancellationToken: cancellationToken);
            // The letters of a sheet repeat, so its SVG has each shape once. A printed page joins several ranges, whose ids start with their first cell.
            OfficeSvgOutlineShapes? outlineShapes = options.SvgTextAsPaths && snapshot.Cells.Count > 0
                ? new OfficeSvgOutlineShapes(options.SvgResourceIdPrefix + "xl-glyph-" + Key(snapshot.Cells[0].Row, snapshot.Cells[0].Column).Replace(':', '-') + "-")
                : null;
            Dictionary<string, ExcelVisualConditionalDataBar> dataBars = BuildDataBarMap(snapshot.ConditionalDataBars);
            Dictionary<string, ExcelVisualConditionalIcon> conditionalIcons = BuildConditionalIconMap(snapshot.ConditionalIcons);
            Dictionary<string, ExcelVisualCell> cellsByAddress = BuildCellMap(snapshot.Cells);

            foreach (ExcelVisualCell cell in snapshot.Cells) {
                cancellationToken.ThrowIfCancellationRequested();
                if (cell.CoveredByMerge) {
                    continue;
                }

                double x = cell.X * scale;
                double y = cell.Y * scale;
                double w = cell.Width * scale;
                double h = cell.Height * scale;
                AppendSvgFragment(builder, budget, fragment => {
                    AppendSvgCellFill(fragment, cell, snapshot, options, scale, diagnostics);
                    if (dataBars.TryGetValue(Key(cell.Row, cell.Column), out ExcelVisualConditionalDataBar? dataBar)) {
                        AppendSvgDataBar(fragment, dataBar, scale);
                    }

                    if (options.Gridlines is { } gridlineColor) {
                        var gridlineAttributes = new StringBuilder();
                        gridlineAttributes
                            .AppendAttribute("fill", "none")
                            .AppendPaintAttribute("stroke", gridlineColor)
                            .AppendNumberAttribute("stroke-width", Math.Max(1D, scale));
                        fragment.AppendRectElement(x, y, w, h, gridlineAttributes.ToString());
                    }

                    AppendSvgBorders(fragment, cell, scale);
                });
            }

            foreach (ExcelVisualCell cell in snapshot.Cells) {
                cancellationToken.ThrowIfCancellationRequested();
                if (cell.CoveredByMerge) {
                    continue;
                }

                AppendSvgFragment(builder, budget, fragment =>
                    AppendSvgCellText(fragment, cell, snapshot, options, textMeasurer, outlineShapes, cellsByAddress, dataBars, conditionalIcons, diagnostics));
            }

            AppendSvgConditionalIcons(builder, snapshot, options, cancellationToken, budget);
            AppendSvgSparklines(builder, snapshot, options, cancellationToken, budget);
            AppendSvgCommentIndicators(builder, snapshot, options, cancellationToken, budget);
            AppendSvgDrawingLayers(builder, snapshot, options, diagnostics, textMeasurer, cancellationToken, budget);

            AppendSvgFragment(builder, budget, fragment => {
                outlineShapes?.AppendDefinitions(fragment);
                fragment.Append("</svg>");
            });
            cancellationToken.ThrowIfCancellationRequested();
            return builder.ToString();
        }

        private static void AppendSvgFragment(
            StringBuilder destination,
            OfficeSvgUtf8CompositionBudget? budget,
            Action<StringBuilder> append) {
            if (budget == null) {
                append(destination);
                return;
            }

            var fragment = new StringBuilder();
            append(fragment);
            budget.Append(destination, fragment.ToString());
        }

        private static void DrawDataBar(OfficeRasterCanvas canvas, ExcelVisualConditionalDataBar dataBar, double scale) {
            OfficeDataBarRenderer.DrawRaster(
                canvas, dataBar.X * scale, dataBar.Y * scale, dataBar.Width * scale, dataBar.Height * scale,
                dataBar.StartRatio, dataBar.Ratio, dataBar.Bar.Color, 2D * scale);
            foreach ((double x, double y, double width, double height, OfficeColor color) in GetDataBarLines(dataBar, scale))
                canvas.FillRectangle(x, y, width, height, color);
        }

        private static void AppendSvgDataBar(StringBuilder builder, ExcelVisualConditionalDataBar dataBar, double scale) {
            OfficeDataBarRenderer.AppendSvg(
                builder, dataBar.X * scale, dataBar.Y * scale, dataBar.Width * scale, dataBar.Height * scale,
                dataBar.StartRatio, dataBar.Ratio, dataBar.Bar.Color, 2D * scale);
            foreach ((double x, double y, double width, double height, OfficeColor color) in GetDataBarLines(dataBar, scale))
                builder.AppendRectElement(x, y, width, height, new StringBuilder().AppendPaintAttribute("fill", color).ToString());
        }

        /// <summary>The border of a bar and the dashes of its axis, each one pixel wide.</summary>
        private static IEnumerable<(double X, double Y, double Width, double Height, OfficeColor Color)> GetDataBarLines(ExcelVisualConditionalDataBar dataBar, double scale) {
            ExcelDataBar bar = dataBar.Bar;
            double left = (dataBar.X + dataBar.Width * bar.StartRatio) * scale, top = (dataBar.Y + 2D) * scale;
            double width = dataBar.Width * bar.Ratio * scale, height = (dataBar.Height - 4D) * scale;
            if (bar.BorderColor is { } border && width > scale * 2D && height > scale * 2D) {
                yield return (left, top, width, scale, border);
                yield return (left, top + height - scale, width, scale, border);
                yield return (left, top + scale, scale, height - scale * 2D, border);
                yield return (left + width - scale, top + scale, scale, height - scale * 2D, border);
            }
            if (bar.AxisRatio is not double axis) yield break;
            for (double y = 0D; y < dataBar.Height; y += 4D)
                yield return ((dataBar.X + dataBar.Width * axis - 0.5D) * scale, (dataBar.Y + y) * scale, scale, Math.Min(3D, dataBar.Height - y) * scale, bar.AxisColor);
        }

        private static Dictionary<string, ExcelVisualConditionalDataBar> BuildDataBarMap(IReadOnlyList<ExcelVisualConditionalDataBar> dataBars) {
            var resolved = new Dictionary<string, ExcelVisualConditionalDataBar>(StringComparer.Ordinal);
            foreach (ExcelVisualConditionalDataBar dataBar in dataBars) {
                string key = Key(dataBar.Row, dataBar.Column);
                if (!resolved.ContainsKey(key)) {
                    resolved[key] = dataBar;
                }
            }

            return resolved;
        }

        private static Dictionary<string, ExcelVisualConditionalIcon> BuildConditionalIconMap(IReadOnlyList<ExcelVisualConditionalIcon> icons) {
            var resolved = new Dictionary<string, ExcelVisualConditionalIcon>(StringComparer.Ordinal);
            foreach (ExcelVisualConditionalIcon icon in icons) {
                string key = Key(icon.Row, icon.Column);
                if (!resolved.ContainsKey(key)) {
                    resolved[key] = icon;
                }
            }

            return resolved;
        }

        private static Dictionary<string, ExcelVisualCell> BuildCellMap(IReadOnlyList<ExcelVisualCell> cells) {
            var resolved = new Dictionary<string, ExcelVisualCell>(cells.Count, StringComparer.Ordinal);
            foreach (ExcelVisualCell cell in cells) {
                resolved[Key(cell.Row, cell.Column)] = cell;
            }

            return resolved;
        }

        private static void RenderRasterChart(
            OfficeRasterCanvas canvas,
            ExcelRangeVisualInfo snapshot,
            ExcelVisualChart chart,
            ExcelImageExportOptions options,
            List<OfficeDiagnostic>? diagnostics,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            double scale = options.Scale;
            if (!TryCreateOfficeChartSnapshot(chart.Snapshot, ChartPoints(chart.Width), ChartPoints(chart.Height), diagnostics, snapshot.SheetName, out OfficeChartSnapshot? officeSnapshot) || officeSnapshot == null) {
                return;
            }

            if (!TryRenderChart(officeSnapshot, diagnostics, snapshot.SheetName + "!" + chart.Snapshot.Name, options.Culture, out OfficeDrawing drawing)) return;
            drawing.Fonts.AddRange(options.Fonts);
            drawing.AppendFontDiagnostics(
                diagnostics ?? new List<OfficeDiagnostic>(),
                snapshot.SheetName + "!" + chart.Snapshot.Name);
            OfficeColor chartBackground = officeSnapshot.Style?.ShowBackground == false ? OfficeColor.Transparent : OfficeColor.White;
            OfficeRasterExportPlan plan = OfficeRasterExportPlanner.Resolve(
                OfficeLength.Points(drawing.Width).ToPixels(),
                OfficeLength.Points(drawing.Height).ToPixels(),
                OfficeImageExportFormat.Png,
                options,
                snapshot.SheetName + "!" + chart.Snapshot.Name);
            if (plan.Diagnostic != null) diagnostics?.Add(plan.Diagnostic);
            OfficeRasterImage chartImage = OfficeDrawingRasterRenderer.Render(
                drawing,
                new OfficeDrawingRasterRenderOptions {
                    Scale = plan.Limit.Scale * 96D / 72D,
                    Background = chartBackground,
                    TextShapingProvider = options.TextShapingProvider,
                    TextShapingLanguage = options.TextShapingLanguage,
                    DiagnosticSink = diagnostics,
                    DiagnosticSource = snapshot.SheetName + "!" + chart.Snapshot.Name,
                    CancellationToken = cancellationToken
                });
            canvas.DrawImage(chartImage, chart.X * scale, chart.Y * scale, chart.Width * scale, chart.Height * scale);
        }

        private static void AppendSvgChart(
            StringBuilder builder,
            ExcelRangeVisualInfo snapshot,
            ExcelVisualChart chart,
            ExcelImageExportOptions options,
            List<OfficeDiagnostic>? diagnostics,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            double scale = options.Scale;
            if (!TryCreateOfficeChartSnapshot(chart.Snapshot, ChartPoints(chart.Width), ChartPoints(chart.Height), diagnostics, snapshot.SheetName, out OfficeChartSnapshot? officeSnapshot) || officeSnapshot == null) {
                return;
            }

            if (!TryRenderChart(officeSnapshot, diagnostics, snapshot.SheetName + "!" + chart.Snapshot.Name, options.Culture, out OfficeDrawing drawing)) return;
            if (options.SvgTextAsPaths) drawing.ApplyImageExportOptions(options);
            else drawing.Fonts.AddRange(options.Fonts);
            drawing.AppendFontDiagnostics(
                diagnostics ?? new List<OfficeDiagnostic>(),
                snapshot.SheetName + "!" + chart.Snapshot.Name);
            string chartSvg = OfficeDrawingSvgExporter.ToSvg(
                drawing,
                1D,
                OfficeSvgSizeUnit.Point,
                imageCodec: null,
                resourceIdPrefix: null,
                cancellationToken,
                embedFonts: false);
            builder.AppendNestedSvg(
                chart.X * scale,
                chart.Y * scale,
                chart.Width * scale,
                chart.Height * scale,
                drawing.Width,
                drawing.Height,
                OfficeSvgFormatting.ExtractSvgInner(chartSvg));
        }

        // The range is laid out in pixels, and a chart in points as in Excel, so its text and lines keep their size beside its frame.
        private static double ChartPoints(double pixels) => OfficeLength.Pixels(pixels).ToPoints();

        // The renderer rejects charts it cannot draw as Office does; the range keeps its other content.
        private static bool TryRenderChart(OfficeChartSnapshot officeSnapshot, List<OfficeDiagnostic>? diagnostics, string source,
            System.Globalization.CultureInfo? culture, out OfficeDrawing drawing) {
            try {
                drawing = OfficeChartDrawingRenderer.Render(officeSnapshot, new OfficeChartRenderOptions { Culture = culture }, diagnostics);
                return true;
            } catch (NotSupportedException error) {
                diagnostics?.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Warning,
                    OfficeDiagnosticCodes.UnsupportedChart,
                    "Worksheet chart cannot be drawn by the shared image renderer: " + error.Message,
                    source));
                drawing = null!;
                return false;
            }
        }

        internal static bool TryCreateOfficeChartSnapshot(ExcelChartInfo snapshot, double width, double height, List<OfficeDiagnostic>? diagnostics, string sheetName, out OfficeChartSnapshot? officeSnapshot) {
            officeSnapshot = null;
            if (!TryMapChartKind(snapshot.ChartType, out OfficeChartType kind, out string? approximation)) {
                diagnostics?.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Warning,
                    OfficeDiagnosticCodes.UnsupportedChart,
                    "Worksheet chart type is not supported by the shared image renderer yet.",
                    sheetName + "!" + snapshot.Name));
                return false;
            }

            if (approximation != null && !IsDrawnWithDepth(snapshot)) {
                diagnostics?.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Warning,
                    IsFlatChartProjection(snapshot.ChartType) ? OfficeDiagnosticCodes.ChartFlattened : OfficeDiagnosticCodes.ChartApproximation,
                    approximation,
                    sheetName + "!" + snapshot.Name));
            }

            foreach (ExcelChartSeries series in snapshot.SourceData.Series.Where(series =>
                series.ChartType.HasValue && series.ChartType.Value != snapshot.ChartType)) {
                if (TryMapCompatibleComboSeriesRenderKind(
                        snapshot.ChartType,
                        series.ChartType!.Value,
                        out _,
                        out _,
                        out string? unsupportedReason)) {
                    continue;
                }

                diagnostics?.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Warning,
                    OfficeDiagnosticCodes.UnsupportedChart,
                    "Excel combo-chart series '" + series.Name + "' cannot be rendered: " + unsupportedReason,
                    sheetName + "!" + snapshot.Name));
                return false;
            }

            foreach (ExcelChartSeries series in snapshot.SourceData.Series.Where(series => series.ChartType.HasValue && series.ChartType.Value != snapshot.ChartType)) {
                if (!TryMapSeriesRenderKind(series.ChartType!.Value, out _, out string? seriesApproximation) || seriesApproximation == null) continue;
                diagnostics?.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Warning,
                    IsFlatChartProjection(series.ChartType.Value) ? OfficeDiagnosticCodes.ChartFlattened : OfficeDiagnosticCodes.ChartApproximation,
                    "Excel combo series '" + series.Name + "': " + seriesApproximation,
                    sheetName + "!" + snapshot.Name));
            }

            OfficeChartData data = new OfficeChartData(
                snapshot.SourceData.Categories,
                snapshot.SourceData.Series.Select(series => snapshot.ChartType == OfficeChartType.Bubble
                    ? (CreateBubbleChartSeries(series) with { ShowInLegend = series.ShowInLegend }).WithLineDetails(series.LineDetails)
                    : new OfficeSeries(series.Name, series.Values) {
                        XValues = series.XValues,
                        Color = ResolveArgb(series.SeriesColorArgb),
                        PointColors = ResolvePointColors(series.PointColorArgb),
                        ShowMarkers = series.ShowMarkers,
                        ShowInLegend = series.ShowInLegend,
                        ConnectLine = series.ConnectLine,
                        MarkerSize = series.MarkerSize,
                        MarkerShape = series.MarkerShape,
                        MarkerOutlineColor = ResolveArgb(series.MarkerOutlineColorArgb),
                        MarkerOutlineWidth = series.MarkerOutlineWidth,
                        StrokeWidth = series.SeriesLineWidth,
                        StrokeDashStyle = series.SeriesLineDashStyle,
                        ChartType = TryMapSeriesRenderKind(series.ChartType ?? snapshot.ChartType, out OfficeChartType seriesKind, out _) ? seriesKind : null,
                        AxisGroup = series.AxisGroup == OfficeChartAxisGroup.Secondary
                        ? OfficeChartAxisGroup.Secondary
                        : OfficeChartAxisGroup.Primary,
                        SeriesStyle = series.SeriesStyle,
                        PointStyles = series.PointStyles,
                        PointExplosions = series.PointExplosions,
                        Trendline = series.Trendline
                    }.WithErrorBars(series.ErrorBars).WithLineDetails(series.LineDetails)));
            officeSnapshot = new OfficeChartSnapshot(kind, data) {
                Name = snapshot.Name,
                Title = snapshot.Title,
                Width = global::OfficeIMO.OfficeLength.Points(Math.Max(1D, width)),
                Height = global::OfficeIMO.OfficeLength.Points(Math.Max(1D, height)),
                Style = snapshot.Style,
                Layout = snapshot.Layout,
                BubbleScalePercent = snapshot.BubbleScalePercent,
                BubbleSizeMode = snapshot.BubbleSizeMode,
                RadialLayout = snapshot.RadialLayout
            };
            if (OfficeChartDrawingRenderer.HasUnsupportedAxisUnitBudget(officeSnapshot)) {
                diagnostics?.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Warning,
                    ExcelImageExportDiagnosticCodes.ChartAxisUnitUnsupported,
                    "Chart axis units exceed the shared renderer tick budget.",
                    sheetName + "!" + snapshot.Name));
                officeSnapshot = null;
                return false;
            }
            return true;
        }

        internal static bool TryMapSeriesRenderKind(OfficeChartType type, out OfficeChartType kind, out string? approximation) {
            if (!TryMapChartKind(type, out kind, out approximation)) {
                return false;
            }

            return kind == OfficeChartType.ColumnClustered ||
                kind == OfficeChartType.ColumnStacked ||
                kind == OfficeChartType.ColumnStacked100 ||
                kind == OfficeChartType.BarClustered ||
                kind == OfficeChartType.BarStacked ||
                kind == OfficeChartType.BarStacked100 ||
                kind == OfficeChartType.Line ||
                kind == OfficeChartType.LineStacked ||
                kind == OfficeChartType.LineStacked100 ||
                kind == OfficeChartType.Area ||
                kind == OfficeChartType.AreaStacked ||
                kind == OfficeChartType.AreaStacked100 ||
                kind == OfficeChartType.Scatter;
        }

        internal static bool TryMapCompatibleComboSeriesRenderKind(
            OfficeChartType baseType,
            OfficeChartType seriesType,
            out OfficeChartType seriesKind,
            out string? approximation,
            out string? unsupportedReason) {
            seriesKind = default;
            approximation = null;
            unsupportedReason = null;

            if (!TryMapSeriesRenderKind(baseType, out OfficeChartType baseKind, out _)) {
                unsupportedReason = "combo-chart base type '" + baseType + "' is not supported by the shared Cartesian chart renderer.";
                return false;
            }

            if (!TryMapSeriesRenderKind(seriesType, out seriesKind, out approximation)) {
                unsupportedReason = "combo-chart series type '" + seriesType + "' is not supported by the shared Cartesian chart renderer.";
                return false;
            }

            if (IsBarChartKind(baseKind) != IsBarChartKind(seriesKind)) {
                unsupportedReason = "combo-chart types '" + baseType + "' and '" + seriesType + "' use incompatible horizontal and vertical category-axis orientations.";
                return false;
            }

            if (IsScatterAxisChartKind(baseKind) != IsScatterAxisChartKind(seriesKind)) {
                unsupportedReason = "combo-chart types '" + baseType + "' and '" + seriesType + "' use incompatible category and scatter axis models.";
                return false;
            }

            return true;
        }

        private static bool IsScatterAxisChartKind(OfficeChartType kind) =>
            kind == OfficeChartType.Scatter;

        private static bool IsBarChartKind(OfficeChartType kind) =>
            kind == OfficeChartType.BarClustered ||
            kind == OfficeChartType.BarStacked ||
            kind == OfficeChartType.BarStacked100;

        /// <summary>Whether the view of a 3-D chart or the bands of a surface chart were read and are drawn.</summary>
        internal static bool IsDrawnWithDepth(ExcelChartInfo snapshot) => snapshot.Layout?.PlotDetails?.ThreeD != null;

        /// <summary>Whether the supported projection discards native three-dimensional geometry.</summary>
        internal static bool IsFlatChartProjection(OfficeChartType type) => type is
            OfficeChartType.Column3DClustered or
            OfficeChartType.Column3DStacked or
            OfficeChartType.Column3DStacked100 or
            OfficeChartType.Bar3DClustered or
            OfficeChartType.Bar3DStacked or
            OfficeChartType.Bar3DStacked100 or
            OfficeChartType.Line3D or
            OfficeChartType.Area3D or
            OfficeChartType.Area3DStacked or
            OfficeChartType.Area3DStacked100 or
            OfficeChartType.Pie3D;

        internal static bool TryMapChartKind(OfficeChartType type, out OfficeChartType kind, out string? approximation) {
            approximation = null;
            switch (type) {
                case OfficeChartType.ColumnClustered:
                    kind = OfficeChartType.ColumnClustered;
                    return true;
                case OfficeChartType.ColumnStacked:
                    kind = OfficeChartType.ColumnStacked;
                    return true;
                case OfficeChartType.ColumnStacked100:
                    kind = OfficeChartType.ColumnStacked100;
                    return true;
                case OfficeChartType.BarClustered:
                    kind = OfficeChartType.BarClustered;
                    return true;
                case OfficeChartType.BarStacked:
                    kind = OfficeChartType.BarStacked;
                    return true;
                case OfficeChartType.BarStacked100:
                    kind = OfficeChartType.BarStacked100;
                    return true;
                case OfficeChartType.Line:
                    kind = OfficeChartType.Line;
                    return true;
                case OfficeChartType.LineStacked:
                    kind = OfficeChartType.LineStacked;
                    return true;
                case OfficeChartType.LineStacked100:
                    kind = OfficeChartType.LineStacked100;
                    return true;
                case OfficeChartType.Area:
                    kind = OfficeChartType.Area;
                    return true;
                case OfficeChartType.AreaStacked:
                    kind = OfficeChartType.AreaStacked;
                    return true;
                case OfficeChartType.AreaStacked100:
                    kind = OfficeChartType.AreaStacked100;
                    return true;
                case OfficeChartType.Pie:
                case OfficeChartType.Pie3D:
                    kind = OfficeChartType.Pie;
                    approximation = type == OfficeChartType.Pie ? null : "Excel 3D pie chart is rendered as a 2D pie chart.";
                    return true;
                case OfficeChartType.PieOfPie:
                case OfficeChartType.BarOfPie:
                    kind = OfficeChartType.Pie;
                    return true;
                case OfficeChartType.Doughnut:
                    kind = OfficeChartType.Doughnut;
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
                case OfficeChartType.Column3DClustered:
                case OfficeChartType.Column3DStacked:
                case OfficeChartType.Column3DStacked100:
                    kind = type == OfficeChartType.Column3DStacked ? OfficeChartType.ColumnStacked : type == OfficeChartType.Column3DStacked100 ? OfficeChartType.ColumnStacked100 : OfficeChartType.ColumnClustered;
                    approximation = "Excel 3D column chart is rendered as a 2D column chart.";
                    return true;
                case OfficeChartType.Bar3DClustered:
                case OfficeChartType.Bar3DStacked:
                case OfficeChartType.Bar3DStacked100:
                    kind = type == OfficeChartType.Bar3DStacked ? OfficeChartType.BarStacked : type == OfficeChartType.Bar3DStacked100 ? OfficeChartType.BarStacked100 : OfficeChartType.BarClustered;
                    approximation = "Excel 3D bar chart is rendered as a 2D bar chart.";
                    return true;
                case OfficeChartType.Line3D:
                    kind = OfficeChartType.Line;
                    approximation = "Excel 3D line chart is rendered as a 2D line chart.";
                    return true;
                case OfficeChartType.Area3D:
                case OfficeChartType.Area3DStacked:
                case OfficeChartType.Area3DStacked100:
                    kind = type == OfficeChartType.Area3DStacked ? OfficeChartType.AreaStacked : type == OfficeChartType.Area3DStacked100 ? OfficeChartType.AreaStacked100 : OfficeChartType.Area;
                    approximation = "Excel 3D area chart is rendered as a 2D area chart.";
                    return true;
                case OfficeChartType.Stock:
                    kind = OfficeChartType.Line;
                    approximation = "Excel stock chart is rendered as a line chart with its high-low lines and up and down bars.";
                    return true;
                case OfficeChartType.Surface:
                case OfficeChartType.SurfaceWireframe:
                case OfficeChartType.SurfaceContour:
                case OfficeChartType.SurfaceContourWireframe:
                    kind = OfficeChartType.Line;
                    approximation = "Excel surface chart is rendered as a line chart without surface bands or their colour scale.";
                    return true;
                default:
                    kind = OfficeChartType.ColumnClustered;
                    return false;
            }
        }

        private static void DrawBorders(OfficeRasterCanvas canvas, ExcelVisualCell cell, double scale) {
            ExcelCellBorderInfo? border = cell.Style.Border;
            if (border == null) {
                return;
            }

            double x = cell.X * scale;
            double y = cell.Y * scale;
            double w = cell.Width * scale;
            double h = cell.Height * scale;
            if (TryCreateBorderBox(border, scale, out OfficeBorderBox borderBox)) {
                OfficeBorderBoxRenderer.DrawRaster(canvas, x, y, w, h, borderBox);
                return;
            }

            DrawBorder(canvas, x, y, x + w, y, border.Top, scale);
            DrawBorder(canvas, x + w, y, x + w, y + h, border.Right, scale);
            DrawBorder(canvas, x, y + h, x + w, y + h, border.Bottom, scale);
            DrawBorder(canvas, x, y, x, y + h, border.Left, scale);
            if (border.DiagonalDown) {
                DrawBorder(canvas, x, y, x + w, y + h, border.Diagonal, scale);
            }

            if (border.DiagonalUp) {
                DrawBorder(canvas, x, y + h, x + w, y, border.Diagonal, scale);
            }
        }

        private static void DrawBorder(OfficeRasterCanvas canvas, double x1, double y1, double x2, double y2, ExcelBorderSideInfo? border, double scale) {
            if (border == null || !TryResolveBorderStroke(border.Style, scale, out ExcelBorderStroke stroke)) {
                return;
            }

            OfficeColor color = ResolveArgb(border.ColorArgb) ?? OfficeColor.Black;
            if (stroke.DoubleLine) {
                canvas.DrawParallelStyledLine(x1, y1, x2, y2, color, stroke.Width, stroke.DoubleLineOffset);
                return;
            }

            canvas.DrawStyledLine(x1, y1, x2, y2, color, stroke.Width, stroke.DashStyle);
        }

        private static void AppendSvgBorders(StringBuilder builder, ExcelVisualCell cell, double scale) {
            ExcelCellBorderInfo? border = cell.Style.Border;
            if (border == null) {
                return;
            }

            double x = cell.X * scale;
            double y = cell.Y * scale;
            double w = cell.Width * scale;
            double h = cell.Height * scale;
            if (TryCreateBorderBox(border, scale, out OfficeBorderBox borderBox)) {
                OfficeBorderBoxRenderer.AppendSvg(builder, x, y, w, h, borderBox);
                return;
            }

            AppendSvgLine(builder, x, y, x + w, y, border.Top, scale);
            AppendSvgLine(builder, x + w, y, x + w, y + h, border.Right, scale);
            AppendSvgLine(builder, x, y + h, x + w, y + h, border.Bottom, scale);
            AppendSvgLine(builder, x, y, x, y + h, border.Left, scale);
            if (border.DiagonalDown) {
                AppendSvgLine(builder, x, y, x + w, y + h, border.Diagonal, scale);
            }

            if (border.DiagonalUp) {
                AppendSvgLine(builder, x, y + h, x + w, y, border.Diagonal, scale);
            }
        }

        private static void AppendSvgLine(StringBuilder builder, double x1, double y1, double x2, double y2, ExcelBorderSideInfo? border, double scale) {
            if (border == null || !TryResolveBorderStroke(border.Style, scale, out ExcelBorderStroke stroke)) {
                return;
            }

            OfficeColor color = ResolveArgb(border.ColorArgb) ?? OfficeColor.Black;
            if (stroke.DoubleLine) {
                builder.AppendParallelLineElements(x1, y1, x2, y2, color, stroke.Width, stroke.DoubleLineOffset);
                return;
            }

            AppendSvgStyledLine(builder, x1, y1, x2, y2, color, stroke.Width, stroke.DashStyle);
        }

        private static void AppendSvgStyledLine(StringBuilder builder, double x1, double y1, double x2, double y2, OfficeColor color, double width, OfficeStrokeDashStyle dashStyle) {
            string? dashArray = dashStyle.GetSvgDashArray(width);
            builder.AppendLineElement(
                x1,
                y1,
                x2,
                y2,
                color,
                width,
                dashStyle,
                dashArray != null && dashStyle == OfficeStrokeDashStyle.Dot ? OfficeStrokeLineCap.Round : null);
        }

        private static bool TryCreateBorderBox(ExcelCellBorderInfo border, double scale, out OfficeBorderBox borderBox) {
            borderBox = default;
            if (!TryCreateBorderSide(border.Left, scale, out OfficeBorderSide? left) ||
                !TryCreateBorderSide(border.Top, scale, out OfficeBorderSide? top) ||
                !TryCreateBorderSide(border.Right, scale, out OfficeBorderSide? right) ||
                !TryCreateBorderSide(border.Bottom, scale, out OfficeBorderSide? bottom)) {
                return false;
            }

            OfficeBorderSide? diagonalDown = null;
            OfficeBorderSide? diagonalUp = null;
            if (border.DiagonalDown || border.DiagonalUp) {
                if (!TryCreateBorderSide(border.Diagonal, scale, out OfficeBorderSide? diagonal)) {
                    return false;
                }

                diagonalDown = border.DiagonalDown ? diagonal : null;
                diagonalUp = border.DiagonalUp ? diagonal : null;
            }

            borderBox = new OfficeBorderBox(left, top, right, bottom, diagonalDown, diagonalUp);
            return borderBox.HasVisibleSide;
        }

        private static bool TryCreateBorderSide(ExcelBorderSideInfo? border, double scale, out OfficeBorderSide? side) {
            side = null;
            if (border == null || !TryResolveBorderStroke(border.Style, scale, out ExcelBorderStroke stroke)) {
                return true;
            }

            OfficeColor color = ResolveArgb(border.ColorArgb) ?? OfficeColor.Black;
            side = new OfficeBorderSide(
                color,
                OfficeLength.Points(stroke.Width),
                stroke.DashStyle,
                stroke.DoubleLine ? OfficeBorderLineKind.Double : OfficeBorderLineKind.Single,
                OfficeLength.Points(stroke.DoubleLineOffset));
            return true;
        }

        private static bool TryResolveBorderStroke(string? style, double scale, out ExcelBorderStroke stroke) {
            double thin = Math.Max(1D, scale);
            string normalized = string.IsNullOrWhiteSpace(style) ? "thin" : style!.Trim().ToLowerInvariant();
            switch (normalized) {
                case "none":
                    stroke = default;
                    return false;
                case "hair":
                    stroke = new ExcelBorderStroke(Math.Max(0.5D, scale * 0.5D), OfficeStrokeDashStyle.Solid, false, 0D);
                    return true;
                case "medium":
                    stroke = new ExcelBorderStroke(Math.Max(2D, scale * 2D), OfficeStrokeDashStyle.Solid, false, 0D);
                    return true;
                case "thick":
                    stroke = new ExcelBorderStroke(Math.Max(3D, scale * 3D), OfficeStrokeDashStyle.Solid, false, 0D);
                    return true;
                case "dotted":
                    stroke = new ExcelBorderStroke(thin, OfficeStrokeDashStyle.Dot, false, 0D);
                    return true;
                case "dashed":
                    stroke = new ExcelBorderStroke(thin, OfficeStrokeDashStyle.Dash, false, 0D);
                    return true;
                case "dashdot":
                    stroke = new ExcelBorderStroke(thin, OfficeStrokeDashStyle.DashDot, false, 0D);
                    return true;
                case "dashdotdot":
                    stroke = new ExcelBorderStroke(thin, OfficeStrokeDashStyle.DashDotDot, false, 0D);
                    return true;
                case "mediumdashed":
                    stroke = new ExcelBorderStroke(Math.Max(2D, scale * 2D), OfficeStrokeDashStyle.Dash, false, 0D);
                    return true;
                case "mediumdashdot":
                case "slantdashdot":
                    stroke = new ExcelBorderStroke(Math.Max(2D, scale * 2D), OfficeStrokeDashStyle.DashDot, false, 0D);
                    return true;
                case "mediumdashdotdot":
                    stroke = new ExcelBorderStroke(Math.Max(2D, scale * 2D), OfficeStrokeDashStyle.DashDotDot, false, 0D);
                    return true;
                case "double":
                    stroke = new ExcelBorderStroke(thin, OfficeStrokeDashStyle.Solid, true, Math.Max(3D, scale * 3D));
                    return true;
                default:
                    stroke = new ExcelBorderStroke(thin, OfficeStrokeDashStyle.Solid, false, 0D);
                    return true;
            }
        }

        private static OfficeAlignment ResolveTextAlignment(string? alignment) {
            if (string.Equals(alignment, "center", StringComparison.OrdinalIgnoreCase)) {
                return OfficeAlignment.Center;
            }

            if (string.Equals(alignment, "right", StringComparison.OrdinalIgnoreCase)) {
                return OfficeAlignment.Right;
            }

            return OfficeAlignment.Left;
        }

        private static OfficeTextVerticalAlignment ResolveTextVerticalAlignment(string? alignment) {
            if (string.Equals(alignment, "center", StringComparison.OrdinalIgnoreCase)) {
                return OfficeTextVerticalAlignment.Center;
            }

            if (string.Equals(alignment, "top", StringComparison.OrdinalIgnoreCase)) {
                return OfficeTextVerticalAlignment.Top;
            }

            return OfficeTextVerticalAlignment.Bottom;
        }

        private static OfficeFontStyle ResolveFontStyle(ExcelCellStyleInfo style) {
            OfficeFontStyle fontStyle = OfficeFontStyle.Regular;
            if (style.Bold) {
                fontStyle |= OfficeFontStyle.Bold;
            }

            if (style.Italic) {
                fontStyle |= OfficeFontStyle.Italic;
            }

            if (style.Underline) {
                fontStyle |= OfficeFontStyle.Underline;
            }

            return fontStyle;
        }

        internal static OfficeColor? ResolveArgb(string? argb) {
            if (string.IsNullOrWhiteSpace(argb)) {
                return null;
            }

            string value = argb!.Trim().TrimStart('#');
            if (value.Length == 8) {
                string rgba = value.Substring(2) + value.Substring(0, 2);
                return OfficeColor.TryParse(rgba, OfficeColorSyntax.Hex, out OfficeColor color) ? color : null;
            }

            return OfficeColor.TryParse(value, OfficeColorSyntax.Hex, out OfficeColor rgbColor) ? rgbColor : null;
        }

        internal static IReadOnlyList<OfficeColor?>? ResolvePointColors(IReadOnlyList<string?>? colors) {
            if (colors == null) {
                return null;
            }

            var resolved = new OfficeColor?[colors.Count];
            bool any = false;
            for (int i = 0; i < colors.Count; i++) {
                resolved[i] = ResolveArgb(colors[i]);
                any |= resolved[i].HasValue;
            }

            return any ? resolved : null;
        }

        private static int ScaledWidth(ExcelRangeVisualInfo snapshot, ExcelImageExportOptions options) => Math.Max(1, (int)Math.Ceiling(snapshot.Width * options.Scale));

        private static int ScaledHeight(ExcelRangeVisualInfo snapshot, ExcelImageExportOptions options) => Math.Max(1, (int)Math.Ceiling(snapshot.Height * options.Scale));

        private static string Number(double value) => OfficeSvgFormatting.FormatNumber(value);

        private static string Key(int row, int column) => row.ToString(CultureInfo.InvariantCulture) + ":" + column.ToString(CultureInfo.InvariantCulture);

        private static string EscapeXml(string text) => OfficeSvgFormatting.Escape(text);

        private readonly struct ExcelBorderStroke {
            internal ExcelBorderStroke(double width, OfficeStrokeDashStyle dashStyle, bool doubleLine, double doubleLineOffset) {
                Width = width;
                DashStyle = dashStyle;
                DoubleLine = doubleLine;
                DoubleLineOffset = doubleLineOffset;
            }

            internal double Width { get; }

            internal OfficeStrokeDashStyle DashStyle { get; }

            internal bool DoubleLine { get; }

            internal double DoubleLineOffset { get; }
        }
    }
}
