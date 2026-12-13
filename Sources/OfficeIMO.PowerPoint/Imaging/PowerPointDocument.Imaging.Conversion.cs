using OfficeIMO.Core.Internal;
using System.Collections.Generic;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    /// <summary>Renders the selected slides using the format and selection in the options.</summary>
    public IReadOnlyList<OfficeImageExportResult> ToImages(PowerPointImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "PowerPoint", () => {
            ThrowIfDisposed();
            return CreateImageExportBatchOperation(options).Export(cancellationToken);
        });

    /// <summary>Renders the selected slides asynchronously using the same options and evidence contract.</summary>
    public Task<IReadOnlyList<OfficeImageExportResult>> ToImagesAsync(PowerPointImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "PowerPoint", () => {
            ThrowIfDisposed();
            return CreateImageExportBatchOperation(options).ExportAsync(cancellationToken);
        });

    /// <summary>Saves the selected slides without retaining their encoded payloads, and returns an aggregate report.</summary>
    public OfficeConversionReport SaveAsImages(string folderPath, PowerPointImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ThrowIfDisposed();
        var timer = Stopwatch.StartNew();
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        OfficeImageExportBatchSaveResult saved = CreateImageExportBatchOperation(options).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("PowerPoint", format, saved.Report.NativeDiagnostics,
            saved.Report.ResultCount, timer.Elapsed, Path.GetFullPath(folderPath));
    }

    /// <summary>Asynchronously saves the selected slides without retaining payloads, and returns an aggregate report.</summary>
    public async Task<OfficeConversionReport> SaveAsImagesAsync(string folderPath,
        PowerPointImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ThrowIfDisposed();
        var timer = Stopwatch.StartNew();
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        OfficeImageExportBatchSaveResult saved = await CreateImageExportBatchOperation(options)
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("PowerPoint", format, saved.Report.NativeDiagnostics,
            saved.Report.ResultCount, timer.Elapsed, Path.GetFullPath(folderPath));
    }
}
