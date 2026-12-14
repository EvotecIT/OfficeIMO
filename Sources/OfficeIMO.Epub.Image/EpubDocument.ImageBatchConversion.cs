using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.Epub.Image;

public static partial class EpubImageExportExtensions {
    /// <summary>Renders a batch using the encoding and selection in the options.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this EpubDocument document, EpubImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "EPUB", () => {
            EpubImageExportOptions resolved = options?.Clone() ?? new EpubImageExportOptions();
            return CreateEpubDocumentImageBatchOperation(document, resolved).Export(cancellationToken);
        });

    /// <summary>Renders a batch asynchronously using the same options and evidence contract.</summary>
    public static Task<IReadOnlyList<OfficeImageExportResult>> ToImagesAsync(this EpubDocument document, EpubImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "EPUB", () => {
            EpubImageExportOptions resolved = options?.Clone() ?? new EpubImageExportOptions();
            return CreateEpubDocumentImageBatchOperation(document, resolved).ExportAsync(cancellationToken);
        });

    /// <summary>Streams selected chapter images to a consumer so each payload can be released before the next one is encoded.</summary>
    public static void ToImages(this EpubDocument document, OfficeImageExportConsumer consumer, EpubImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "EPUB", consumer, each => {
            ArgumentNullException.ThrowIfNull(consumer);
            EpubImageExportOptions resolved = options?.Clone() ?? new EpubImageExportOptions();
            CreateEpubDocumentImageBatchOperation(document, resolved).ExportEach(each, cancellationToken);
        });

    /// <summary>Asynchronously streams selected chapter images to a consumer and resolves external resources through the configured resolver.</summary>
    public static Task ToImagesAsync(this EpubDocument document, OfficeImageExportAsyncConsumer consumer, EpubImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "EPUB", consumer, each => {
            ArgumentNullException.ThrowIfNull(consumer);
            EpubImageExportOptions resolved = options?.Clone() ?? new EpubImageExportOptions();
            return CreateEpubDocumentImageBatchOperation(document, resolved).ExportEachAsync(each, cancellationToken);
        });

    /// <summary>Saves selected images without retaining payloads and returns aggregate conversion evidence.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this EpubDocument document, string folderPath,
        EpubImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        EpubImageExportOptions resolved = options?.Clone() ?? new EpubImageExportOptions();
        OfficeImageExportBatchSaveResult saved = CreateEpubDocumentImageBatchOperation(document, resolved).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("EPUB", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Asynchronously saves selected images, retaining paths and evidence rather than encoded payloads.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this EpubDocument document, string folderPath,
        EpubImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        EpubImageExportOptions resolved = options?.Clone() ?? new EpubImageExportOptions();
        OfficeImageExportBatchSaveResult saved = await CreateEpubDocumentImageBatchOperation(document, resolved)
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("EPUB", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<EpubImageExportOptions> CreateEpubDocumentImageBatchOperation(
        EpubDocument document, EpubImageExportOptions options) {
        ArgumentNullException.ThrowIfNull(document);
        return new OfficeImageExportBatchOperation<EpubImageExportOptions>(options, options.Format, options.FileConflict,
            (_, effective) => {
                var results = new List<OfficeImageExportResult>();
                RenderImages(document, results.Add, effective, CancellationToken.None);
                return results.AsReadOnly();
            },
            exportEach: (_, effective, consumer, token) => RenderImages(document, consumer, effective, token),
            exportEachAsync: (_, effective, consumer, token) => RenderImagesAsync(document, consumer, effective, token));
    }
}
