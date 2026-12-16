using OfficeIMO.Core.Internal;
using System.Collections.Generic;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    /// <summary>Renders the selected slides using the format and selection in the options.</summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public IReadOnlyList<OfficeImageExportResult> ToImages(PowerPointImageExportOptions? options = null,
#pragma warning restore RS0026
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "PowerPoint", () => {
            ThrowIfDisposed();
            return CreateImageExportBatchOperation(options).Export(cancellationToken);
        });

    /// <summary>Renders the selected slides asynchronously and returns the images with their aggregate fidelity report.</summary>
    public async Task<OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>> ToImagesAsync(
        PowerPointImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ThrowIfDisposed();
        var timer = Stopwatch.StartNew();
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        IReadOnlyList<OfficeImageExportResult> images = await CreateImageExportBatchOperation(options)
            .ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>(images,
            OfficeImageExportEvidence.CreateReport("PowerPoint", format,
                images.SelectMany(image => image.Diagnostics), images.Count, timer.Elapsed));
    }

    /// <summary>Saves the selected slides without retaining their encoded payloads, and returns an aggregate report.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public OfficeConversionReport SaveAsImages(string folderPath, PowerPointImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ThrowIfDisposed();
        var timer = Stopwatch.StartNew();
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        OfficeImageExportBatchSaveResult saved = CreateImageExportBatchOperation(options).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("PowerPoint", format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Asynchronously saves the selected slides without retaining payloads, and returns an aggregate report.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public async Task<OfficeConversionReport> SaveAsImagesAsync(string folderPath,
        PowerPointImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ThrowIfDisposed();
        var timer = Stopwatch.StartNew();
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        OfficeImageExportBatchSaveResult saved = await CreateImageExportBatchOperation(options)
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("PowerPoint", format, saved, timer.Elapsed, folderPath);
    }
}
