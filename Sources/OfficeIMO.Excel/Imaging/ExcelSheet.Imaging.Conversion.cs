using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    /// <summary>
    /// Renders the worksheet area that <see cref="ExcelImageExportOptions.Scope"/> selects as one image, using the encoding in
    /// <see cref="OfficeImageExportOptions.Format"/>. A page selector is rejected; use <see cref="ToImages"/> for page-break pages.
    /// </summary>
    public OfficeImageExportResult ToImage(ExcelImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToImage(options, out report, cancellationToken));

    /// <summary>Renders the worksheet and returns its immutable fidelity report.</summary>
    internal OfficeImageExportResult ToImage(ExcelImageExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeWorksheetImageOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(resolved).Export(cancellationToken);
        report = OfficeImageExportEvidence.CreateReport("Excel", result, timer.Elapsed);
        return result;
    }

    /// <summary>Renders the worksheet on a worker thread and returns the encoded image with its conversion report. The report is returned in the result, not passed to <see cref="OfficeOutputOptions.OnReport"/>.</summary>
    public async Task<OfficeConversionResult<OfficeImageExportResult>> ToImageAsync(ExcelImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeWorksheetImageOptions(options);
        OfficeImageExportResult image = await CreateImageExportOperation(resolved).ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<OfficeImageExportResult>(image, OfficeImageExportEvidence.CreateReport("Excel", image, timer.Elapsed));
    }

    /// <summary>Writes the worksheet to a file and returns its fidelity report.</summary>
    public OfficeConversionReport SaveAsImage(string path, ExcelImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeWorksheetImageOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(resolved).Save(path, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Excel", result, timer.Elapsed);
    }

    /// <summary>Writes the worksheet to a caller-owned stream and returns its fidelity report.</summary>
    public OfficeConversionReport SaveAsImage(Stream stream, ExcelImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeWorksheetImageOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(resolved).Save(stream, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Excel", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the worksheet to a file and returns its fidelity report.</summary>
    public async Task<OfficeConversionReport> SaveAsImageAsync(string path,
        ExcelImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeWorksheetImageOptions(options);
        OfficeImageExportResult result = await CreateImageExportOperation(resolved)
            .SaveAsync(path, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Excel", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the worksheet to a caller-owned stream and returns its fidelity report.</summary>
    public async Task<OfficeConversionReport> SaveAsImageAsync(Stream stream,
        ExcelImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeWorksheetImageOptions(options);
        OfficeImageExportResult result = await CreateImageExportOperation(resolved)
            .SaveAsync(stream, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Excel", result, timer.Elapsed);
    }
}
