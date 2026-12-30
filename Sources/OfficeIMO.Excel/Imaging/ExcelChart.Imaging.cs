using OfficeIMO.Core.Internal;
#pragma warning disable RS0026 // The required path or stream selects the SaveAsImage destination.
using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public sealed partial class ExcelChart {
        /// <summary>Renders this chart on its own, without the worksheet around it.</summary>
        /// <remarks>Scheme colors and series without explicit colors resolve against the workbook theme.</remarks>
        /// <param name="options">Image format, size and rendering settings; a null <see cref="OfficeChartImageExportOptions.Width"/> or <see cref="OfficeChartImageExportOptions.Height"/> uses the chart's anchor size.</param>
        /// <param name="cancellationToken">Token used to cancel rendering.</param>
        /// <returns>The encoded image, its size and the rendering diagnostics.</returns>
        /// <exception cref="NotSupportedException">The shared chart renderer cannot draw this chart; the message gives the reason.</exception>
        public OfficeImageExportResult ToImage(OfficeChartImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
            OfficeImageReportDelivery.Image(options, "Excel", () => OfficeChartImageExporter.ToImage(CreateImageSource(), options, cancellationToken));

        /// <summary>Renders this chart and writes the image to a file.</summary>
        /// <param name="path">Destination file path.</param>
        /// <param name="options">Image format, size and rendering settings.</param>
        /// <param name="cancellationToken">Token used to cancel rendering.</param>
        /// <returns>The conversion report with the rendering diagnostics.</returns>
        /// <exception cref="NotSupportedException">The shared chart renderer cannot draw this chart; the message gives the reason.</exception>
        public OfficeConversionReport SaveAsImage(string path, OfficeChartImageExportOptions? options = null,
            CancellationToken cancellationToken = default) {
            return OfficeChartImageExporter.SaveAsImage(CreateImageSource(), path, options, cancellationToken);
        }

        /// <summary>Renders this chart and writes the image to a caller-owned stream.</summary>
        /// <param name="stream">Destination stream.</param>
        /// <param name="options">Image format, size and rendering settings.</param>
        /// <param name="cancellationToken">Token used to cancel rendering.</param>
        /// <returns>The conversion report with the rendering diagnostics.</returns>
        /// <exception cref="NotSupportedException">The shared chart renderer cannot draw this chart; the message gives the reason.</exception>
        public OfficeConversionReport SaveAsImage(Stream stream, OfficeChartImageExportOptions? options = null,
            CancellationToken cancellationToken = default) {
            return OfficeChartImageExporter.SaveAsImage(CreateImageSource(), stream, options, cancellationToken);
        }

        /// <summary>Renders this chart on its own on a worker thread, without the worksheet around it.</summary>
        /// <param name="options">Image format, size and rendering settings; a null <see cref="OfficeChartImageExportOptions.Width"/> or <see cref="OfficeChartImageExportOptions.Height"/> uses the chart's anchor size.</param>
        /// <param name="cancellationToken">Token used to cancel rendering.</param>
        /// <returns>The encoded image with its rendering diagnostics, and the conversion report. The report is returned in the result rather than passed to the options callback.</returns>
        /// <exception cref="NotSupportedException">The shared chart renderer cannot draw this chart; the message gives the reason.</exception>
        public Task<OfficeConversionResult<OfficeImageExportResult>> ToImageAsync(OfficeChartImageExportOptions? options = null,
            CancellationToken cancellationToken = default) =>
            RunDetached(options, snapshot => {
                var timer = System.Diagnostics.Stopwatch.StartNew();
                OfficeImageExportResult image = OfficeChartImageExporter.ToImage(CreateImageSource(), snapshot, cancellationToken);
                return new OfficeConversionResult<OfficeImageExportResult>(image,
                    OfficeImageExportEvidence.CreateReport("Excel", image, timer.Elapsed));
            }, cancellationToken);

        /// <summary>Renders this chart on a worker thread and writes the image to a file.</summary>
        /// <param name="path">Destination file path.</param>
        /// <param name="options">Image format, size and rendering settings.</param>
        /// <param name="cancellationToken">Token used to cancel rendering.</param>
        /// <returns>The conversion report with the rendering diagnostics.</returns>
        /// <exception cref="NotSupportedException">The shared chart renderer cannot draw this chart; the message gives the reason.</exception>
        public Task<OfficeConversionReport> SaveAsImageAsync(string path, OfficeChartImageExportOptions? options = null,
            CancellationToken cancellationToken = default) =>
            RunDetached(options, snapshot => SaveAsImage(path, snapshot, cancellationToken), cancellationToken);

        /// <summary>Renders this chart on a worker thread and writes the image to a caller-owned stream.</summary>
        /// <param name="stream">Destination stream.</param>
        /// <param name="options">Image format, size and rendering settings.</param>
        /// <param name="cancellationToken">Token used to cancel rendering.</param>
        /// <returns>The conversion report with the rendering diagnostics.</returns>
        /// <exception cref="NotSupportedException">The shared chart renderer cannot draw this chart; the message gives the reason.</exception>
        public Task<OfficeConversionReport> SaveAsImageAsync(Stream stream, OfficeChartImageExportOptions? options = null,
            CancellationToken cancellationToken = default) =>
            RunDetached(options, snapshot => SaveAsImage(stream, snapshot, cancellationToken), cancellationToken);

        // Copies the options before the worker starts, so later changes to the caller's instance do not reach this export.
        private static Task<T> RunDetached<T>(OfficeChartImageExportOptions? options, Func<OfficeChartImageExportOptions, T> export,
            CancellationToken cancellationToken) {
            OfficeChartImageExportOptions snapshot = (options ?? new OfficeChartImageExportOptions())
                .CreateEffectiveImageExportOptions<OfficeChartImageExportOptions>();
            return Task.Run(() => export(snapshot), cancellationToken);
        }

        /// <summary>Tries to expose this chart through the shared dependency-free chart contract at its anchor size.</summary>
        /// <remarks>Reads the saved chart part and the workbook theme, so charts in loaded workbooks project the same way as charts built in this session.</remarks>
        /// <param name="snapshot">The cached chart data and supported presentation metadata.</param>
        /// <returns>True when the shared chart renderer can draw the chart.</returns>
        public bool TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot) {
            snapshot = null!;
            if (!TryGetSnapshot(out ExcelChartInfo info)) return false;
            // The renderer path sizes snapshots in pixels; the public snapshot reports the anchor in points.
            if (!ExcelRangeImageRenderer.TryCreateOfficeChartSnapshot(info,
                OfficeLength.Pixels(ExcelImageExportLimits.ExtentPixels(info.Width)).ToPoints(),
                OfficeLength.Pixels(ExcelImageExportLimits.ExtentPixels(info.Height)).ToPoints(),
                null, _sheetName, out OfficeChartSnapshot? created) || created == null) return false;
            snapshot = _chartEx != null ? OfficeOpenXmlChartExReader.AsStoredType(created, _chartEx.ReadPart().Root, cells: true) : created;
            return true;
        }

        private OfficeChartImageSource CreateImageSource() {
            // Round each complete anchor extent once, as the chart snapshot does, so the image keeps the anchor's aspect ratio.
            (OfficeLength width, OfficeLength height) = GetAnchorSize(null);
            string name = Name is { Length: > 0 } chartName ? chartName : "Chart";
            string source = _sheetName + "!" + name;
            return new OfficeChartImageSource("Excel", name, source,
                OfficeLength.Pixels(ExcelImageExportLimits.ExtentPixels(width)), OfficeLength.Pixels(ExcelImageExportLimits.ExtentPixels(height)),
                (width, height, fidelity, diagnostics) => CreateRenderSnapshot(width, height, fidelity, diagnostics, out _));
        }

        /// <summary>Counts the bands of a surface chart, which follow the steps of its value axis. Returns 0 for a chart that can't be drawn.</summary>
        internal int CountSurfaceBands() {
            int bands = 0;
            try {
                OfficeChartSnapshot snapshot = CreateRenderSnapshot(null, null, OfficeChartFidelity.BestEffort, new List<OfficeDiagnostic>(), out _);
                OfficeChartDrawingRenderer.Render(snapshot, null, diagnostics: null, bandsCounted: count => bands = count);
            } catch (Exception error) when (error is NotSupportedException or InvalidOperationException) {
                return 0;
            }
            return bands;
        }

        private OfficeChartSnapshot CreateRenderSnapshot(double? width, double? height, OfficeChartFidelity fidelity,
            List<OfficeDiagnostic> diagnostics, out ExcelChartInfo info) {
            if (!TryGetSnapshot(fidelity, out info, out string? unsupportedReason)) {
                if (unsupportedReason != null) {
                    throw new NotSupportedException(OfficeChartImageExporter.UnsupportedChartMessage + unsupportedReason);
                }
                throw new InvalidOperationException(
                    "The chart data could not be resolved into a renderable snapshot.");
            }

            diagnostics.AddRange(info.Diagnostics);
            int firstNewDiagnostic = diagnostics.Count;
            if (!ExcelRangeImageRenderer.TryCreateOfficeChartSnapshot(
                info,
                width ?? ExcelImageExportLimits.ExtentPixels(info.Width),
                height ?? ExcelImageExportLimits.ExtentPixels(info.Height),
                diagnostics,
                _sheetName,
                out OfficeChartSnapshot? officeSnapshot) || officeSnapshot == null) {
                throw new NotSupportedException(diagnostics.Count > firstNewDiagnostic
                    ? OfficeChartImageExporter.UnsupportedChartMessage + diagnostics[diagnostics.Count - 1].Message
                    : "The chart type cannot be rendered by the shared Office chart renderer.");
            }
            return officeSnapshot;
        }

    }
}
