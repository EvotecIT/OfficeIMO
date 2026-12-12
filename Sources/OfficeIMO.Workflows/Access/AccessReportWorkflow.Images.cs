using System.Diagnostics;
using System.Globalization;
using OfficeIMO.Access;
using OfficeIMO.Drawing;

namespace OfficeIMO.Workflows;

public static partial class AccessReportWorkflow {
    /// <summary>Renders selected report pages to images in selector order. Positions in the supplied list start at one.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(IReadOnlyList<AccessReportPage> pages,
        AccessReportImageOptions options, CancellationToken cancellationToken = default) =>
        Images(pages, options, cancellationToken).Export(cancellationToken);

    /// <summary>Delivers each accepted image in order without collecting the entire batch in memory.</summary>
    /// <remarks>Cancellation or a later failure does not retract images already delivered to the consumer.</remarks>
    public static void ToImages(IReadOnlyList<AccessReportPage> pages, OfficeImageExportConsumer consumer,
        AccessReportImageOptions options, CancellationToken cancellationToken = default) =>
        Images(pages, options, cancellationToken).ExportEach(consumer, cancellationToken);

    /// <summary>Renders selected pages asynchronously in selector order.</summary>
    public static Task<IReadOnlyList<OfficeImageExportResult>> ToImagesAsync(IReadOnlyList<AccessReportPage> pages,
        AccessReportImageOptions options, CancellationToken cancellationToken = default) =>
        Images(pages, options, cancellationToken).ExportAsync(cancellationToken);

    /// <summary>Awaits the consumer for each accepted image before delivering the next.</summary>
    public static Task ToImagesAsync(IReadOnlyList<AccessReportPage> pages, OfficeImageExportAsyncConsumer consumer,
        AccessReportImageOptions options, CancellationToken cancellationToken = default) =>
        Images(pages, options, cancellationToken).ExportEachAsync(consumer, cancellationToken);

    /// <summary>Saves selected pages to individual files and returns aggregate conversion evidence.</summary>
    public static OfficeConversionReport SaveAsImages(IReadOnlyList<AccessReportPage> pages, string folderPath,
        AccessReportImageOptions options, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        var operation = Images(pages, options, cancellationToken);
        var format = options.Format;
        var saved = operation.SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Access", format, saved.Report.NativeDiagnostics,
            saved.Report.ResultCount, timer.Elapsed, Path.GetFullPath(folderPath));
    }

    /// <summary>Asynchronously saves images in order without retaining earlier payloads.</summary>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(IReadOnlyList<AccessReportPage> pages, string folderPath,
        AccessReportImageOptions options, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        var operation = Images(pages, options, cancellationToken);
        var format = options.Format;
        var saved = await operation.SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Access", format, saved.Report.NativeDiagnostics,
            saved.Report.ResultCount, timer.Elapsed, Path.GetFullPath(folderPath));
    }

    private static OfficeImageExportBatchOperation<AccessReportImageOptions> Images(IReadOnlyList<AccessReportPage> pages,
        AccessReportImageOptions options, CancellationToken cancellationToken) {
        if (pages == null) throw new ArgumentNullException(nameof(pages));
        if (options == null) throw new ArgumentNullException(nameof(options));
        cancellationToken.ThrowIfCancellationRequested();
        if (pages.Count == 0) throw new ArgumentException("Supply at least one report page.", nameof(pages));
        return OfficeImageExportAdapter.CreateOperation(pages, options, (page, number, effective, token) => {
            if (page == null) throw new ArgumentException("Supply non-null report pages.", nameof(pages));
            var drawing = page.CreateDrawing(page.DefaultFont.WithFamilyName(effective.FontFamily), token);
            return drawing.ToImage(effective, token).WithIdentity("Page " + number.ToString(CultureInfo.InvariantCulture), "Access");
        });
    }
}
