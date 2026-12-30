using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private OfficeImageExportResult RenderWorksheetImageResult(
            OfficeImageExportFormat format,
            WorksheetImageRangeResolution range,
            ExcelImageExportOptions options,
            ExcelHeaderFooterInfo? headerFooterSnapshot,
            ExcelSourceImageBudget sourceImageBudget,
            int pageNumber,
            int pageCount,
            CancellationToken cancellationToken = default,
            OfficeImageExportEncodingBudget? encodingBudget = null) {
            if (format == OfficeImageExportFormat.Svg &&
                (options.PageBreaks == ExcelImageExportPageBreaks.Manual) &&
                encodingBudget != null) {
                OfficeImageExportResult? boundedResult = null;
                encodingBudget.EncodeWithinRemainingBudget(
                    remaining => {
                        boundedResult = RenderWorksheetImageResultCore(
                            format,
                            range,
                            options,
                            headerFooterSnapshot,
                            sourceImageBudget,
                            pageNumber,
                            pageCount,
                            cancellationToken,
                            encodingBudget: null,
                            maximumSvgUtf8Bytes: remaining);
                        return boundedResult.Bytes;
                    },
                    cancellationToken);
                return boundedResult!;
            }

            return RenderWorksheetImageResultCore(
                format,
                range,
                options,
                headerFooterSnapshot,
                sourceImageBudget,
                pageNumber,
                pageCount,
                cancellationToken,
                encodingBudget,
                maximumSvgUtf8Bytes: null);
        }

        private OfficeImageExportResult RenderWorksheetImageResultCore(
            OfficeImageExportFormat format,
            WorksheetImageRangeResolution range,
            ExcelImageExportOptions options,
            ExcelHeaderFooterInfo? headerFooterSnapshot,
            ExcelSourceImageBudget sourceImageBudget,
            int pageNumber,
            int pageCount,
            CancellationToken cancellationToken,
            OfficeImageExportEncodingBudget? encodingBudget,
            long? maximumSvgUtf8Bytes) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeImageExportFormat workingFormat = format == OfficeImageExportFormat.Svg
                ? OfficeImageExportFormat.Svg
                : OfficeImageExportFormat.Png;
            bool directFinalRaster = format.IsRaster() &&
                                     format == workingFormat &&
                                     !(options.PageBreaks == ExcelImageExportPageBreaks.Manual);
            bool directFinalSvg = format == OfficeImageExportFormat.Svg &&
                                  !(options.PageBreaks == ExcelImageExportPageBreaks.Manual);
            OfficeImageExportResult result;
            ExcelRasterRenderState rasterState;
            if ((options.PageBreaks == ExcelImageExportPageBreaks.Manual) &&
                TryCreatePrintTitleLayout(range.Range, out PrintTitleLayout layout)) {
                result = RenderPrintTitleLayout(
                    workingFormat,
                    format,
                    range,
                    options,
                    layout,
                    sourceImageBudget,
                    out rasterState,
                    cancellationToken,
                    maximumSvgUtf8Bytes);
            } else {
                ExcelRangeVisualInfo snapshot = ExcelRangeVisualSnapshotBuilder.Build(this, range.Range, options, range.Diagnostics, sourceImageBudget);
                result = ExcelRangeImageRenderer.Render(
                    snapshot,
                    workingFormat,
                    options,
                    format,
                    directFinalRaster,
                    out rasterState,
                    cancellationToken,
                    directFinalRaster || directFinalSvg ? encodingBudget : null,
                    maximumSvgUtf8Bytes,
                    embedSvgFonts: directFinalSvg);
            }

            if ((options.PageBreaks == ExcelImageExportPageBreaks.Manual)) {
                result = ApplyPageSetupCanvas(
                    workingFormat,
                    format,
                    result,
                    options,
                    ref rasterState,
                    cancellationToken,
                    maximumSvgUtf8Bytes);
                result = ApplyHeaderFooterTextChrome(
                    workingFormat,
                    format,
                    result,
                    options,
                    headerFooterSnapshot,
                    pageNumber,
                    pageCount,
                    ref rasterState,
                    cancellationToken,
                    maximumSvgUtf8Bytes);
            }

            if (workingFormat == OfficeImageExportFormat.Svg) {
                result = ApplyFinalSvgOutputBounds(result, options, cancellationToken, maximumSvgUtf8Bytes);
                if (!directFinalSvg) result = EmbedSvgFonts(result, options, cancellationToken, maximumSvgUtf8Bytes);
            }

            if (format == OfficeImageExportFormat.Svg) {
                if (!directFinalSvg && !maximumSvgUtf8Bytes.HasValue) encodingBudget?.Reserve(result.Bytes.Length);
                return options.EnsureAccepted(result);
            }
            if (directFinalRaster) return options.EnsureAccepted(result);
            cancellationToken.ThrowIfCancellationRequested();
            if (!OfficeRasterImageDecoder.TryDecode(
                    result.Bytes,
                    new OfficeRasterDecodeOptions { CancellationToken = cancellationToken },
                    out OfficeRasterImage? image,
                    out _) || image == null) {
                throw new InvalidOperationException("The worksheet raster composition could not be decoded for final image encoding.");
            }

            return options.EnsureAccepted(new OfficeImageExportResult(
                format,
                result.Width,
                result.Height,
                encodingBudget == null
                    ? OfficeRasterImageEncoder.Encode(
                        image,
                        format,
                        rasterState.EncodingOptions,
                        options.MaxOutputBytes,
                        cancellationToken)
                    : OfficeRasterImageEncoder.Encode(
                        image,
                        format,
                        rasterState.EncodingOptions,
                        encodingBudget,
                        cancellationToken),
                result.Name,
                result.Source,
                result.Diagnostics));
        }

        // The parts of a printed page share their fonts, so the page embeds them when it is complete.
        private static OfficeImageExportResult EmbedSvgFonts(
            OfficeImageExportResult result,
            ExcelImageExportOptions options,
            CancellationToken cancellationToken,
            long? maximumSvgUtf8Bytes) {
            if (options.Fonts.Faces.Count == 0) return result;
            string svg = OfficeDrawingSvgExporter.EmbedFonts(
                System.Text.Encoding.UTF8.GetString(result.Bytes),
                options.Fonts,
                options.SvgResourceIdPrefix,
                maximumSvgUtf8Bytes,
                cancellationToken);
            return new OfficeImageExportResult(
                result.Format,
                result.Width,
                result.Height,
                System.Text.Encoding.UTF8.GetBytes(svg),
                result.Name,
                result.Source,
                result.Diagnostics);
        }

        private static OfficeImageExportResult ApplyFinalSvgOutputBounds(
            OfficeImageExportResult result,
            ExcelImageExportOptions options,
            CancellationToken cancellationToken,
            long? maximumSvgUtf8Bytes) {
            ExcelImageExportOptions fitOptions = options.Clone();
            fitOptions.Scale = 1D;
            double scale = fitOptions.GetEffectiveScale(result.Width, result.Height);
            if (scale >= 1D) {
                return result;
            }

            int width = Math.Max(1, (int)Math.Ceiling(result.Width * scale));
            int height = Math.Max(1, (int)Math.Ceiling(result.Height * scale));
            string inner = OfficeSvgFormatting.ExtractSvgInner(
                System.Text.Encoding.UTF8.GetString(result.Bytes));
            string scaledInner = "<g transform=\"scale(" +
                OfficeSvgFormatting.FormatNumber(scale) +
                ")\">" + inner + "</g>";
            byte[] bytes = maximumSvgUtf8Bytes.HasValue
                ? OfficeImageComposer.ComposeSvgBytes(
                    width,
                    height,
                    options.BackgroundColor,
                    new[] { OfficeImageLayer.FromSvgInner(scaledInner, 0D, 0D, width, height) },
                    maximumSvgUtf8Bytes.Value,
                    cancellationToken)
                : OfficeImageComposer.ComposeSvgBytes(
                    width,
                    height,
                    options.BackgroundColor,
                    new[] { OfficeImageLayer.FromSvgInner(scaledInner, 0D, 0D, width, height) });
            return new OfficeImageExportResult(
                result.Format,
                width,
                height,
                bytes,
                result.Name,
                result.Source,
                result.Diagnostics);
        }

        private OfficeImageExportResult RenderPrintTitleLayout(
            OfficeImageExportFormat format,
            OfficeImageExportFormat rasterPlanningFormat,
            WorksheetImageRangeResolution range,
            ExcelImageExportOptions options,
            PrintTitleLayout layout,
            ExcelSourceImageBudget sourceImageBudget,
            out ExcelRasterRenderState rasterState,
            CancellationToken cancellationToken,
            long? maximumSvgUtf8Bytes) {
            cancellationToken.ThrowIfCancellationRequested();
            var diagnostics = new List<OfficeDiagnostic>(range.Diagnostics);
            List<PrintTitleVisualComponent> visuals = CreatePrintTitleVisualComponents(layout, options, diagnostics, sourceImageBudget);
            double logicalWidth = visuals.Count == 0 ? 0D : visuals.Max(component => component.X + component.Snapshot.Width);
            double logicalHeight = visuals.Count == 0 ? 0D : visuals.Max(component => component.Y + component.Snapshot.Height);
            double renderScale = options.Scale;
            OfficeRasterExportPlan? rasterPlan = null;
            if (format == OfficeImageExportFormat.Svg) {
                rasterState = new ExcelRasterRenderState(renderScale, options.RasterEncoding);
            } else {
                rasterPlan = OfficeRasterExportPlanner.Resolve(
                    logicalWidth,
                    logicalHeight,
                    rasterPlanningFormat,
                    options,
                    Name + "!" + range.Range);
                rasterState = ExcelRasterRenderState.FromPlan(rasterPlan.Value);
                renderScale = rasterState.Scale;
                if (rasterPlan.Value.Diagnostic != null) {
                    diagnostics.Add(ExcelRangeImageRenderer.DescribeReducedSheet(rasterPlan.Value.Diagnostic));
                }
            }

            List<PrintTitleComponent> components = RenderPrintTitleComponents(
                visuals,
                format,
                options,
                renderScale,
                diagnostics,
                cancellationToken,
                maximumSvgUtf8Bytes);
            int outputWidth = format == OfficeImageExportFormat.Svg
                ? Math.Max(1, (int)Math.Ceiling(components.Max(component => component.X + component.Width)))
                : rasterPlan!.Value.Limit.PixelWidth;
            int outputHeight = format == OfficeImageExportFormat.Svg
                ? Math.Max(1, (int)Math.Ceiling(components.Max(component => component.Y + component.Height)))
                : rasterPlan!.Value.Limit.PixelHeight;

            if (format == OfficeImageExportFormat.Svg) {
                byte[] bytes = maximumSvgUtf8Bytes.HasValue
                    ? OfficeImageComposer.ComposeSvgBytes(
                        outputWidth,
                        outputHeight,
                        options.BackgroundColor,
                        components.Select(component => component.ToLayer()),
                        maximumSvgUtf8Bytes.Value,
                        cancellationToken)
                    : OfficeImageComposer.ComposeSvgBytes(
                        outputWidth,
                        outputHeight,
                        options.BackgroundColor,
                        components.Select(component => component.ToLayer()));
                return new OfficeImageExportResult(
                    format,
                    outputWidth,
                    outputHeight,
                    bytes,
                    Name,
                    Name + "!" + range.Range,
                    diagnostics.AsReadOnly());
            }

            OfficeRasterImage image = OfficeImageComposer.ComposeRaster(
                outputWidth,
                outputHeight,
                options.BackgroundColor,
                components.Select(component => component.ToLayer()),
                beforeLayers: null,
                afterLayers: null,
                fonts: null,
                cancellationToken: cancellationToken);
            return new OfficeImageExportResult(
                format,
                outputWidth,
                outputHeight,
                OfficeRasterImageEncoder.Encode(
                    image,
                    format,
                    rasterState.EncodingOptions,
                    ExcelRangeImageRenderer.ResolveEncodingByteCeiling(options),
                    cancellationToken),
                Name,
                Name + "!" + range.Range,
                diagnostics.AsReadOnly());
        }

        private List<PrintTitleVisualComponent> CreatePrintTitleVisualComponents(
            PrintTitleLayout layout,
            ExcelImageExportOptions options,
            List<OfficeDiagnostic> diagnostics,
            ExcelSourceImageBudget sourceImageBudget) {
            var components = new List<PrintTitleVisualComponent>();
            PrintTitleVisualComponent? corner = layout.CornerRange == null
                ? null
                : CreatePrintTitleVisualComponent(layout.CornerRange, 0D, 0D, options, diagnostics, sourceImageBudget);
            PrintTitleVisualComponent? rowTitles = layout.RowTitleRange == null
                ? null
                : CreatePrintTitleVisualComponent(layout.RowTitleRange, corner?.Snapshot.Width ?? 0D, 0D, options, diagnostics, sourceImageBudget);
            PrintTitleVisualComponent? columnTitles = layout.ColumnTitleRange == null
                ? null
                : CreatePrintTitleVisualComponent(layout.ColumnTitleRange, 0D, rowTitles?.Snapshot.Height ?? 0D, options, diagnostics, sourceImageBudget);
            PrintTitleVisualComponent body = CreatePrintTitleVisualComponent(
                layout.BodyRange,
                columnTitles?.Snapshot.Width ?? 0D,
                rowTitles?.Snapshot.Height ?? 0D,
                options,
                diagnostics,
                sourceImageBudget);

            if (corner != null) {
                components.Add(corner);
            }

            if (rowTitles != null) {
                components.Add(rowTitles);
            }

            if (columnTitles != null) {
                components.Add(columnTitles);
            }

            components.Add(body);
            return components;
        }

        private PrintTitleVisualComponent CreatePrintTitleVisualComponent(
            string range,
            double x,
            double y,
            ExcelImageExportOptions options,
            List<OfficeDiagnostic> diagnostics,
            ExcelSourceImageBudget sourceImageBudget) {
            ArgumentNullException.ThrowIfNull(options);

            if (options.Scale <= 0D || double.IsNaN(options.Scale) || double.IsInfinity(options.Scale)) {
                throw new ArgumentOutOfRangeException(nameof(options), "Scale must be a finite positive number.");
            }

            ExcelRangeVisualInfo snapshot = ExcelRangeVisualSnapshotBuilder.Build(this, range, options, sourceImageBudget: sourceImageBudget);
            if (snapshot.Diagnostics.Count > 0) {
                diagnostics.AddRange(snapshot.Diagnostics);
            }

            return new PrintTitleVisualComponent(range, x, y, snapshot);
        }

        private static List<PrintTitleComponent> RenderPrintTitleComponents(
            IReadOnlyList<PrintTitleVisualComponent> visuals,
            OfficeImageExportFormat format,
            ExcelImageExportOptions options,
            double renderScale,
            List<OfficeDiagnostic> diagnostics,
            CancellationToken cancellationToken,
            long? maximumSvgUtf8Bytes) {
            ExcelImageExportOptions renderOptions = options.Clone();
            renderOptions.Scale = renderScale;
            var components = new List<PrintTitleComponent>(visuals.Count);
            foreach (PrintTitleVisualComponent visual in visuals) {
                cancellationToken.ThrowIfCancellationRequested();
                components.Add(RenderPrintTitleComponent(
                    visual,
                    format,
                    renderOptions,
                    diagnostics,
                    cancellationToken,
                    maximumSvgUtf8Bytes));
            }

            return components;
        }

        private static PrintTitleComponent RenderPrintTitleComponent(
            PrintTitleVisualComponent visual,
            OfficeImageExportFormat format,
            ExcelImageExportOptions renderOptions,
            List<OfficeDiagnostic> diagnostics,
            CancellationToken cancellationToken,
            long? maximumSvgUtf8Bytes) {
            var componentDiagnostics = new List<OfficeDiagnostic>();
            OfficeRasterImage? raster = null;
            string svgInner = string.Empty;
            if (format == OfficeImageExportFormat.Svg) {
                string svg = ExcelRangeImageRenderer.RenderSvg(
                    visual.Snapshot,
                    renderOptions,
                    componentDiagnostics,
                    cancellationToken,
                    maximumSvgUtf8Bytes,
                    embedFonts: false);
                svgInner = OfficeSvgFormatting.ExtractSvgInner(svg);
            } else {
                raster = ExcelRangeImageRenderer.RenderRaster(visual.Snapshot, renderOptions, componentDiagnostics, cancellationToken);
            }

            if (componentDiagnostics.Count > 0) {
                diagnostics.AddRange(componentDiagnostics);
            }

            double x = visual.X * renderOptions.Scale;
            double y = visual.Y * renderOptions.Scale;
            double width = visual.Snapshot.Width * renderOptions.Scale;
            double height = visual.Snapshot.Height * renderOptions.Scale;
            if (format == OfficeImageExportFormat.Svg) {
                x = Math.Ceiling(x);
                y = Math.Ceiling(y);
                width = Math.Ceiling(width);
                height = Math.Ceiling(height);
            }

            return new PrintTitleComponent(
                visual.Range,
                x,
                y,
                width,
                height,
                raster,
                svgInner);
        }

        private bool TryCreatePrintTitleLayout(string bodyRange, out PrintTitleLayout layout) {
            layout = default;
            ExcelPrintTitles titles = ReadPrintTitles();
            if ((!titles.HasRows && !titles.HasColumns) ||
                !ExcelA1.TryParseRange(bodyRange, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                return false;
            }

            bool repeatRows = titles.HasRows &&
                titles.FirstRow.GetValueOrDefault() > 0 &&
                titles.LastRow.GetValueOrDefault() >= titles.FirstRow.GetValueOrDefault() &&
                firstRow > titles.LastRow.GetValueOrDefault();
            bool repeatColumns = titles.HasColumns &&
                titles.FirstColumn.GetValueOrDefault() > 0 &&
                titles.LastColumn.GetValueOrDefault() >= titles.FirstColumn.GetValueOrDefault() &&
                firstColumn > titles.LastColumn.GetValueOrDefault();
            if (!repeatRows && !repeatColumns) {
                return false;
            }

            string? rowTitleRange = repeatRows
                ? ToRange(titles.FirstRow.GetValueOrDefault(), firstColumn, titles.LastRow.GetValueOrDefault(), lastColumn)
                : null;
            string? columnTitleRange = repeatColumns
                ? ToRange(firstRow, titles.FirstColumn.GetValueOrDefault(), lastRow, titles.LastColumn.GetValueOrDefault())
                : null;
            string? cornerRange = repeatRows && repeatColumns
                ? ToRange(titles.FirstRow.GetValueOrDefault(), titles.FirstColumn.GetValueOrDefault(), titles.LastRow.GetValueOrDefault(), titles.LastColumn.GetValueOrDefault())
                : null;
            layout = new PrintTitleLayout(bodyRange, rowTitleRange, columnTitleRange, cornerRange);
            return true;
        }

        private readonly struct PrintTitleLayout {
            internal PrintTitleLayout(string bodyRange, string? rowTitleRange, string? columnTitleRange, string? cornerRange) {
                BodyRange = bodyRange;
                RowTitleRange = rowTitleRange;
                ColumnTitleRange = columnTitleRange;
                CornerRange = cornerRange;
            }

            internal string BodyRange { get; }
            internal string? RowTitleRange { get; }
            internal string? ColumnTitleRange { get; }
            internal string? CornerRange { get; }
        }

        private sealed class PrintTitleVisualComponent {
            internal PrintTitleVisualComponent(
                string range,
                double x,
                double y,
                ExcelRangeVisualInfo snapshot) {
                Range = range;
                X = x;
                Y = y;
                Snapshot = snapshot;
            }

            internal string Range { get; }
            internal double X { get; }
            internal double Y { get; }
            internal ExcelRangeVisualInfo Snapshot { get; }
        }

        private sealed class PrintTitleComponent {
            internal PrintTitleComponent(
                string range,
                double x,
                double y,
                double width,
                double height,
                OfficeRasterImage? raster,
                string svgInner) {
                Range = range;
                X = x;
                Y = y;
                Width = width;
                Height = height;
                Raster = raster;
                SvgInner = svgInner;
            }

            internal string Range { get; }
            internal double X { get; }
            internal double Y { get; }
            internal double Width { get; }
            internal double Height { get; }
            internal OfficeRasterImage? Raster { get; }
            internal string SvgInner { get; }

            internal OfficeImageLayer ToLayer() =>
                Raster != null
                    ? OfficeImageLayer.FromRaster(Raster, X, Y, Width, Height)
                    : OfficeImageLayer.FromSvgInner(SvgInner, X, Y, Width, Height);
        }
    }
}
