using OfficeIMO.Core.Internal;
using System.Threading.Tasks;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher;

/// <summary>Renders Publisher surfaces through the existing native projection and shared image policies.</summary>
public static class PublisherDocumentImageConversionExtensions {
    /// <summary>Renders the pages chosen by <see cref="OfficeImageExportOptions.PageSelector"/> in <see cref="OfficeImageExportOptions.Format"/>, in selector order, retaining source and encoding diagnostics.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this PublisherDocument document,
        PublisherImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "Publisher", () => CreateOperation(document, options).Export(cancellationToken));

    /// <summary>Renders selected source pages asynchronously and returns the images with their fidelity report.</summary>
    public static async Task<OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>> ToImagesAsync(this PublisherDocument document,
        PublisherImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        IReadOnlyList<OfficeImageExportResult> images = await OfficeImageReportDelivery.ImagesAsync(options, "Publisher",
            () => CreateOperation(document, options).ExportAsync(cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>(images,
            OfficeImageExportEvidence.CreateReport("Publisher", format, images.SelectMany(image => image.Diagnostics), images.Count, timer.Elapsed));
    }

    /// <summary>Saves selected pages with atomic files, bounded output and fidelity acceptance.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this PublisherDocument document, string folderPath,
        PublisherImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        var operation = CreateOperation(document, options);
        var saved = operation.SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Publisher", format,
            saved, timer.Elapsed, folderPath);
    }

    /// <summary>Saves selected pages asynchronously without retaining completed image payloads.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this PublisherDocument document, string folderPath,
        PublisherImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        var operation = CreateOperation(document, options);
        var saved = await operation.SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Publisher", format,
            saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<PublisherImageExportOptions> CreateOperation(PublisherDocument document,
        PublisherImageExportOptions? options) {
        ArgumentNullException.ThrowIfNull(document);
        // Pages only read the document while they render, so the adapter may render them concurrently.
        return OfficeImageExportAdapter.CreateOperation(document.Pages, options ?? new PublisherImageExportOptions(), (page, number, effective, token) =>
            OfficeImageExportEvidence.AttachSourceReport(
                page.CreateDrawing().ExportImage(effective, token).WithIdentity(page.Name, "Publisher"),
                document.ReadReport));
    }
}
