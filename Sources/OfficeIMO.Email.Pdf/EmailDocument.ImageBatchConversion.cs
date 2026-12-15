using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.Email;

public static partial class EmailImageExportExtensions {
    /// <summary>Renders a batch using the encoding and selection in the options.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this EmailDocument document, EmailImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "Email", () => {
            EmailImageExportOptions resolved = options?.Clone() ?? new EmailImageExportOptions();
            return CreateEmailDocumentImageBatchOperation(document, resolved).Export(cancellationToken);
        });

    /// <summary>Renders a batch asynchronously using the same options and evidence contract.</summary>
    public static Task<IReadOnlyList<OfficeImageExportResult>> ToImagesAsync(this EmailDocument document, EmailImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "Email", () => {
            EmailImageExportOptions resolved = options?.Clone() ?? new EmailImageExportOptions();
            return CreateEmailDocumentImageBatchOperation(document, resolved).ExportAsync(cancellationToken);
        });

    /// <summary>Streams selected images to a consumer so each payload can be released before the next one is encoded.</summary>
    public static void ToImages(this EmailDocument document, OfficeImageExportConsumer consumer, EmailImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "Email", consumer, each => {
            ArgumentNullException.ThrowIfNull(consumer);
            EmailImageExportOptions resolved = options?.Clone() ?? new EmailImageExportOptions();
            CreateEmailDocumentImageBatchOperation(document, resolved).ExportEach(each, cancellationToken);
        });

    /// <summary>Asynchronously streams selected images to a consumer and resolves external resources through the configured resolver.</summary>
    public static Task ToImagesAsync(this EmailDocument document, OfficeImageExportAsyncConsumer consumer, EmailImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "Email", consumer, each => {
            ArgumentNullException.ThrowIfNull(consumer);
            EmailImageExportOptions resolved = options?.Clone() ?? new EmailImageExportOptions();
            return CreateEmailDocumentImageBatchOperation(document, resolved).ExportEachAsync(each, cancellationToken);
        });

    /// <summary>Saves selected images without retaining payloads and returns aggregate conversion evidence.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this EmailDocument document, string folderPath,
        EmailImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        EmailImageExportOptions resolved = options?.Clone() ?? new EmailImageExportOptions();
        OfficeImageExportBatchSaveResult saved = CreateEmailDocumentImageBatchOperation(document, resolved).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Email", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Asynchronously saves selected images, retaining paths and evidence rather than encoded payloads.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this EmailDocument document, string folderPath,
        EmailImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        EmailImageExportOptions resolved = options?.Clone() ?? new EmailImageExportOptions();
        OfficeImageExportBatchSaveResult saved = await CreateEmailDocumentImageBatchOperation(document, resolved)
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Email", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<EmailImageExportOptions> CreateEmailDocumentImageBatchOperation(
        EmailDocument document, EmailImageExportOptions options) {
        ArgumentNullException.ThrowIfNull(document);
        return new OfficeImageExportBatchOperation<EmailImageExportOptions>(options, options.Format, options.FileConflict,
            (_, effective) => {
                var results = new List<OfficeImageExportResult>();
                RenderImages(document, results.Add, effective, CancellationToken.None);
                return results.AsReadOnly();
            },
            exportEach: (_, effective, consumer, token) => RenderImages(document, consumer, effective, token),
            exportEachAsync: (_, effective, consumer, token) => RenderImagesAsync(document, consumer, effective, token));
    }
}
