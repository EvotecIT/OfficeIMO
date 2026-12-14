using OfficeIMO.Core.Internal;
using System.Threading.Tasks;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.DjVu;

/// <summary>Renders DjVu surfaces through the existing native projection and shared image policies.</summary>
public static class DjVuDocumentImageConversionExtensions {
    /// <summary>Renders the pages chosen by <see cref="OfficeImageExportOptions.PageSelector"/> in <see cref="OfficeImageExportOptions.Format"/>, in selector order, retaining source and encoding diagnostics.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this DjVuDocument document,
        DjVuImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "DjVu", () => CreateOperation(document, options).Export(cancellationToken));

    /// <summary>Streams selected images without retaining earlier encoded payloads.</summary>
    public static void ToImages(this DjVuDocument document, OfficeImageExportConsumer consumer,
        DjVuImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "DjVu", consumer, each => CreateOperation(document, options).ExportEach(each, cancellationToken));

    /// <summary>Renders selected source pages asynchronously with shared cancellation and deadlines.</summary>
    public static Task<IReadOnlyList<OfficeImageExportResult>> ToImagesAsync(this DjVuDocument document,
        DjVuImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "DjVu", () => CreateOperation(document, options).ExportAsync(cancellationToken));

    /// <summary>Saves selected pages with atomic files, bounded output and fidelity acceptance.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this DjVuDocument document, string folderPath,
        DjVuImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        var operation = CreateOperation(document, options);
        var saved = operation.SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("DjVu", format,
            saved, timer.Elapsed, folderPath);
    }

    /// <summary>Saves selected pages asynchronously without retaining completed image payloads.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this DjVuDocument document, string folderPath,
        DjVuImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        var operation = CreateOperation(document, options);
        var saved = await operation.SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("DjVu", format,
            saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<DjVuImageExportOptions> CreateOperation(DjVuDocument document,
        DjVuImageExportOptions? options) {
        ArgumentNullException.ThrowIfNull(document);
        // Pages only read the loaded document while they render, so the adapter may render them concurrently.
        return OfficeImageExportAdapter.CreateOperation(document.Pages, options ?? new DjVuImageExportOptions(), (page, number, effective, token) =>
            page.ToImageCore(effective, token).WithIdentity("Page " + number, "DjVu"));
    }
}
