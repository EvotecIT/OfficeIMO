using OfficeIMO.Core.Internal;
using System.Collections.Generic;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    /// <summary>
    /// Renders the worksheet as one image per print-area area or page-break page, using the encoding in
    /// <see cref="OfficeImageExportOptions.Format"/>. <see cref="OfficeImageExportOptions.PageSelector"/> picks pages by position.
    /// </summary>
    public IReadOnlyList<OfficeImageExportResult> ToImages(ExcelImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "Excel", () => {
            ExcelImageExportOptions resolved = NormalizeWorksheetOptions(options);
            return CreateImageExportBatchOperation(resolved).Export(cancellationToken);
        });

    /// <summary>Renders the worksheet's images asynchronously using the same options and evidence contract.</summary>
    public Task<IReadOnlyList<OfficeImageExportResult>> ToImagesAsync(ExcelImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "Excel", () => {
            ExcelImageExportOptions resolved = NormalizeWorksheetOptions(options);
            return CreateImageExportBatchOperation(resolved).ExportAsync(cancellationToken);
        });

    /// <summary>Saves the worksheet's images without retaining their encoded payloads, and returns an aggregate report.</summary>
    public OfficeConversionReport SaveAsImages(string folderPath, ExcelImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeWorksheetOptions(options);
        OfficeImageExportBatchSaveResult saved = CreateImageExportBatchOperation(resolved).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Excel", resolved.Format, saved.Report.NativeDiagnostics,
            saved.Report.ResultCount, timer.Elapsed, Path.GetFullPath(folderPath));
    }

    /// <summary>Asynchronously saves the worksheet's images without retaining payloads, and returns an aggregate report.</summary>
    public async Task<OfficeConversionReport> SaveAsImagesAsync(string folderPath,
        ExcelImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeWorksheetOptions(options);
        OfficeImageExportBatchSaveResult saved = await CreateImageExportBatchOperation(resolved)
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Excel", resolved.Format, saved.Report.NativeDiagnostics,
            saved.Report.ResultCount, timer.Elapsed, Path.GetFullPath(folderPath));
    }
}
