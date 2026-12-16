using OfficeIMO.Core.Internal;
using System.Threading.Tasks;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

/// <summary>Renders ODG surfaces through the existing native projection and shared image policies.</summary>
public static class OdgDocumentImageConversionExtensions {
    /// <summary>Renders selected source pages in caller order, retaining source and encoding diagnostics.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this OdgDocument document,
        OfficeImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "ODG", () => CreateOperation(document, options).Export(cancellationToken));

    /// <summary>Renders selected source pages asynchronously with shared cancellation and deadlines.</summary>
    /// <remarks>The result carries the combined findings of every image; <c>OnReport</c> is not called.</remarks>
    public static async Task<OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>> ToImagesAsync(this OdgDocument document,
        OfficeImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        IReadOnlyList<OfficeImageExportResult> images = await CreateOperation(document, options).ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>(images,
            OfficeImageExportEvidence.CreateReport("ODG", format,
                images.SelectMany(image => image.Diagnostics), images.Count, timer.Elapsed));
    }

    /// <summary>Saves selected pages with atomic files, bounded output and fidelity acceptance.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this OdgDocument document, string folderPath,
        OfficeImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        var operation = CreateOperation(document, options);
        var saved = operation.SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("ODG", format,
            saved, timer.Elapsed, folderPath);
    }

    /// <summary>Saves selected pages asynchronously without retaining completed image payloads.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this OdgDocument document, string folderPath,
        OfficeImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        var operation = CreateOperation(document, options);
        var saved = await operation.SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("ODG", format,
            saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<OfficeImageExportOptions> CreateOperation(OdgDocument document,
        OfficeImageExportOptions? options) {
        ArgumentNullException.ThrowIfNull(document);
        OfficeImageExportOptions snapshot = (options ?? new OfficeImageExportOptions()).SnapshotForUnits(72D);
        return OfficeImageExportAdapter.CreateOperation(document.Pages, snapshot, (page, number, effective, token) => {
            var profile = new OfficeRenderingProfile("ODG image", effective.Fonts, effective.TextShapingProvider, effective.TextShapingLanguage, effective.ImageCodec);
            var drawing = page.ConvertToDrawing(profile, token);
            return effective.EnsureAccepted(OfficeImageExportEvidence.AttachSourceReport(drawing.Value.ToImage(effective, token).WithIdentity("Page " + number, "ODG"), drawing.Report));
        });
    }
}
