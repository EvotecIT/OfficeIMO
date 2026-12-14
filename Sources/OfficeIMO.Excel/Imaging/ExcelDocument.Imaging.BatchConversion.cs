using OfficeIMO.Core.Internal;
using System.Collections.Generic;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel;

public partial class ExcelDocument {
    /// <summary>
    /// Renders the workbook's worksheets using the encoding in <see cref="OfficeImageExportOptions.Format"/>, one image per
    /// worksheet area or page. <see cref="OfficeImageExportOptions.PageSelector"/> picks worksheets by position or name.
    /// </summary>
    public IReadOnlyList<OfficeImageExportResult> ToImages(ExcelImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "Excel", () => {
            ExcelImageExportOptions resolved = NormalizeWorkbookOptions(options);
            return CreateImageExportBatchOperation(resolved).Export(cancellationToken);
        });

    /// <summary>Renders a batch asynchronously using the same options and evidence contract.</summary>
    public Task<IReadOnlyList<OfficeImageExportResult>> ToImagesAsync(ExcelImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "Excel", () => {
            ExcelImageExportOptions resolved = NormalizeWorkbookOptions(options);
            return CreateImageExportBatchOperation(resolved).ExportAsync(cancellationToken);
        });

    /// <summary>Saves the selected worksheet images without retaining their encoded payloads, and returns an aggregate report.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public OfficeConversionReport SaveAsImages(string folderPath, ExcelImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeWorkbookOptions(options);
        OfficeImageExportBatchSaveResult saved = CreateImageExportBatchOperation(resolved).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Excel", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Asynchronously saves the selected worksheet images without retaining payloads, and returns an aggregate report.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public async Task<OfficeConversionReport> SaveAsImagesAsync(string folderPath,
        ExcelImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeWorkbookOptions(options);
        OfficeImageExportBatchSaveResult saved = await CreateImageExportBatchOperation(resolved)
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Excel", resolved.Format, saved, timer.Elapsed, folderPath);
    }
}
