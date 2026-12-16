using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

public static partial class VisioImageExportExtensions {
    /// <summary>
    /// Renders every page, or the pages <see cref="OfficeImageExportOptions.PageSelector"/> selects by number or name, in the
    /// format set by <see cref="OfficeImageExportOptions.Format"/>. Up to <see cref="OfficeImageExportOptions.MaxDegreeOfParallelism"/>
    /// pages render at once; results keep the selection order.
    /// </summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this VisioDocument document, VisioImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "Visio", () => CreateBatchOperation(document, options).Export(cancellationToken));

    /// <summary>Renders the selected pages asynchronously and returns the images with their fidelity report.</summary>
    public static async Task<OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>> ToImagesAsync(this VisioDocument document,
        VisioImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportBatchOperation<VisioImageExportOptions> operation = CreateBatchOperation(document, options, out OfficeImageExportFormat format);
        IReadOnlyList<OfficeImageExportResult> images = await operation.ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>(images,
            OfficeImageExportEvidence.CreateReport("Visio", format, images.SelectMany(image => image.Diagnostics), images.Count, timer.Elapsed));
    }

    /// <summary>Saves the selected page images to a folder without retaining payloads and returns aggregate conversion evidence.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this VisioDocument document, string folderPath,
        VisioImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportBatchOperation<VisioImageExportOptions> operation = CreateBatchOperation(document, options, out OfficeImageExportFormat format);
        OfficeImageExportBatchSaveResult saved = operation.SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Visio", format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Asynchronously saves the selected page images to a folder and returns aggregate conversion evidence.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this VisioDocument document, string folderPath,
        VisioImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportBatchOperation<VisioImageExportOptions> operation = CreateBatchOperation(document, options, out OfficeImageExportFormat format);
        OfficeImageExportBatchSaveResult saved = await operation.SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Visio", format, saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<VisioImageExportOptions> CreateBatchOperation(
        VisioDocument document, VisioImageExportOptions? options) => CreateBatchOperation(document, options, out _);

    private static OfficeImageExportBatchOperation<VisioImageExportOptions> CreateBatchOperation(
        VisioDocument document, VisioImageExportOptions? options, out OfficeImageExportFormat format) {
        ArgumentNullException.ThrowIfNull(document);
        VisioImageExportOptions snapshot = options?.Clone() ?? new VisioImageExportOptions();
        format = snapshot.Format;
        return new OfficeImageExportBatchOperation<VisioImageExportOptions>(snapshot, snapshot.Format, snapshot.FileConflict,
            (_, effective) => {
                var results = new List<OfficeImageExportResult>();
                ExportPages(document, effective, results.Add, CancellationToken.None);
                return results.AsReadOnly();
            },
            exportEach: (_, effective, consumer, token) => ExportPages(document, effective, consumer, token));
    }
}
