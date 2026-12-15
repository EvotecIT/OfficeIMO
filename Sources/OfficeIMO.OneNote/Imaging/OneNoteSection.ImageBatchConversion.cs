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
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this OneNoteSection section, OneNoteImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "OneNote", () => CreateBatchOperation(section, options).Export(cancellationToken));

    /// <summary>Renders the selected pages asynchronously and returns the images with their fidelity report.</summary>
    public static async Task<OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>> ToImagesAsync(this OneNoteSection section,
        OneNoteImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OneNoteImageExportOptions snapshot = options?.Clone() ?? new OneNoteImageExportOptions();
        IReadOnlyList<OfficeImageExportResult> images = await CreateBatchOperation(section, snapshot).ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>(images,
            OfficeImageExportEvidence.CreateReport("OneNote", snapshot.Format, images.SelectMany(image => image.Diagnostics), images.Count, timer.Elapsed));
    }

    /// <summary>Saves the selected page images to a folder without retaining payloads and returns aggregate conversion evidence.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this OneNoteSection section, string folderPath,
        OneNoteImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OneNoteImageExportOptions snapshot = options?.Clone() ?? new OneNoteImageExportOptions();
        OfficeImageExportBatchSaveResult saved = CreateBatchOperation(section, snapshot).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("OneNote", snapshot.Format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Asynchronously saves the selected page images to a folder and returns aggregate conversion evidence.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this OneNoteSection section, string folderPath,
        OneNoteImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OneNoteImageExportOptions snapshot = options?.Clone() ?? new OneNoteImageExportOptions();
        OfficeImageExportBatchSaveResult saved = await CreateBatchOperation(section, snapshot)
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("OneNote", snapshot.Format, saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<OneNoteImageExportOptions> CreateBatchOperation(
        OneNoteSection section, OneNoteImageExportOptions? options) {
        ArgumentNullException.ThrowIfNull(section);
        OneNoteImageExportOptions snapshot = options?.Clone() ?? new OneNoteImageExportOptions();
        return new OfficeImageExportBatchOperation<OneNoteImageExportOptions>(snapshot, snapshot.Format, snapshot.FileConflict,
            (_, effective) => {
                var results = new List<OfficeImageExportResult>();
                OneNoteImageExportEngine.ExportSection(section, effective, results.Add, CancellationToken.None);
                return results.AsReadOnly();
            },
            exportEach: (_, effective, consumer, token) => OneNoteImageExportEngine.ExportSection(section, effective, consumer, token));
    }
}
