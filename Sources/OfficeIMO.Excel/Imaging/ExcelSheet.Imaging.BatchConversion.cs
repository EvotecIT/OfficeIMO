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

    /// <summary>Renders the worksheet's images asynchronously and returns the images with their conversion report. The report is returned in the result, not passed to <see cref="OfficeOutputOptions.OnReport"/>.</summary>
    public async Task<OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>> ToImagesAsync(ExcelImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeWorksheetOptions(options);
        IReadOnlyList<OfficeImageExportResult> images = await CreateImageExportBatchOperation(resolved).ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>(images,
            OfficeImageExportEvidence.CreateReport("Excel", resolved.Format, images.SelectMany(image => image.Diagnostics), images.Count, timer.Elapsed));
    }

    /// <summary>Saves the worksheet's images without retaining their encoded payloads, and returns an aggregate report.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public OfficeConversionReport SaveAsImages(string folderPath, ExcelImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeWorksheetOptions(options);
        OfficeImageExportBatchSaveResult saved = CreateImageExportBatchOperation(resolved).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Excel", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Asynchronously saves the worksheet's images without retaining payloads, and returns an aggregate report.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public async Task<OfficeConversionReport> SaveAsImagesAsync(string folderPath,
        ExcelImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeWorksheetOptions(options);
        OfficeImageExportBatchSaveResult saved = await CreateImageExportBatchOperation(resolved)
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Excel", resolved.Format, saved, timer.Elapsed, folderPath);
    }
}
