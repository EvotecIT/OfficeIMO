using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.Core.Internal;

/// <summary>Delivers image findings to synchronous callbacks and async result objects.</summary>
internal static class OfficeImageReportDelivery {
    internal static OfficeImageExportResult Image(OfficeImageExportOptions? options, string source, Func<OfficeImageExportResult> export) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            var timer = Stopwatch.StartNew();
            OfficeImageExportResult image = export();
            report = OfficeImageExportEvidence.CreateReport(source, image, timer.Elapsed);
            return image;
        });

    internal static IReadOnlyList<OfficeImageExportResult> Images(OfficeImageExportOptions? options, string source,
        Func<IReadOnlyList<OfficeImageExportResult>> export) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            var timer = Stopwatch.StartNew();
            OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
            IReadOnlyList<OfficeImageExportResult> images = export();
            report = BatchReport(source, format, images, timer.Elapsed);
            return images;
        });

    internal static async Task<OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>> ImagesAsync(
        OfficeImageExportOptions? options, string source, Func<Task<IReadOnlyList<OfficeImageExportResult>>> export) {
        var timer = Stopwatch.StartNew();
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        IReadOnlyList<OfficeImageExportResult> images = await export().ConfigureAwait(false);
        return new OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>(images,
            BatchReport(source, format, images, timer.Elapsed));
    }

    private static OfficeConversionReport BatchReport(string source, OfficeImageExportFormat format,
        IReadOnlyList<OfficeImageExportResult> images, TimeSpan elapsed) =>
        OfficeImageExportEvidence.CreateReport(source, format, images.SelectMany(image => image.Diagnostics), images.Count, elapsed);
}
