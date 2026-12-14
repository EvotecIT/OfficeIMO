using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote;

public static partial class OneNoteImageExportExtensions {
    /// <summary>
    /// Renders every page, or the pages <see cref="OfficeImageExportOptions.PageSelector"/> selects by position or title, in the
    /// format set by <see cref="OfficeImageExportOptions.Format"/>. Up to <see cref="OfficeImageExportOptions.MaxDegreeOfParallelism"/>
    /// pages render at once; results keep the selection order.
    /// </summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this OneNoteSection section, OneNotePageRenderingOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "OneNote", () => CreateBatchOperation(section, options).Export(cancellationToken));

    /// <summary>Streams the selected page images to <paramref name="consumer"/> in selection order without retaining earlier payloads.</summary>
    public static void ToImages(this OneNoteSection section, OfficeImageExportConsumer consumer, OneNotePageRenderingOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "OneNote", consumer, each =>
            CreateBatchOperation(section, options).ExportEach(each, cancellationToken));

    /// <summary>Renders the selected pages asynchronously with the same options and evidence contract.</summary>
    public static Task<IReadOnlyList<OfficeImageExportResult>> ToImagesAsync(this OneNoteSection section, OneNotePageRenderingOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "OneNote", () => CreateBatchOperation(section, options).ExportAsync(cancellationToken));

    /// <summary>Asynchronously delivers the selected page images with backpressure and cooperative cancellation.</summary>
    public static Task ToImagesAsync(this OneNoteSection section, OfficeImageExportAsyncConsumer consumer,
        OneNotePageRenderingOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "OneNote", consumer, each =>
            CreateBatchOperation(section, options).ExportEachAsync(each, cancellationToken));

    /// <summary>Saves the selected page images to a folder without retaining payloads and returns aggregate conversion evidence.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this OneNoteSection section, string folderPath,
        OneNotePageRenderingOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OneNotePageRenderingOptions snapshot = options?.Clone() ?? new OneNotePageRenderingOptions();
        OfficeImageExportBatchSaveResult saved = CreateBatchOperation(section, snapshot).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("OneNote", snapshot.Format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Asynchronously saves the selected page images to a folder and returns aggregate conversion evidence.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this OneNoteSection section, string folderPath,
        OneNotePageRenderingOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OneNotePageRenderingOptions snapshot = options?.Clone() ?? new OneNotePageRenderingOptions();
        OfficeImageExportBatchSaveResult saved = await CreateBatchOperation(section, snapshot)
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("OneNote", snapshot.Format, saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<OneNotePageRenderingOptions> CreateBatchOperation(
        OneNoteSection section, OneNotePageRenderingOptions? options) {
        ArgumentNullException.ThrowIfNull(section);
        OneNotePageRenderingOptions snapshot = options?.Clone() ?? new OneNotePageRenderingOptions();
        return new OfficeImageExportBatchOperation<OneNotePageRenderingOptions>(snapshot, snapshot.Format, snapshot.FileConflict,
            (_, effective) => {
                var results = new List<OfficeImageExportResult>();
                OneNoteImageExportEngine.ExportSection(section, effective, results.Add, CancellationToken.None);
                return results.AsReadOnly();
            },
            exportEach: (_, effective, consumer, token) => OneNoteImageExportEngine.ExportSection(section, effective, consumer, token));
    }
}
