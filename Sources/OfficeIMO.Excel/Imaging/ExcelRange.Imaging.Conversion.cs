using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel;

public sealed partial class ExcelRange {
    /// <summary>Renders the range using the encoding in <see cref="OfficeImageExportOptions.Format"/>.</summary>
    public OfficeImageExportResult ToImage(ExcelImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToImage(options, out report, cancellationToken));

    /// <summary>Renders the range and returns its immutable fidelity report.</summary>
    internal OfficeImageExportResult ToImage(ExcelImageExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(resolved).Export(cancellationToken);
        report = OfficeImageExportEvidence.CreateReport("Excel", result, timer.Elapsed);
        return result;
    }

    /// <summary>Renders the range on a worker thread and returns the encoded image with its conversion report. The report is returned in the result, not passed to <see cref="OfficeOutputOptions.OnReport"/>.</summary>
    public async Task<OfficeConversionResult<OfficeImageExportResult>> ToImageAsync(ExcelImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeOptions(options);
        OfficeImageExportResult image = await CreateImageExportOperation(resolved).ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<OfficeImageExportResult>(image, OfficeImageExportEvidence.CreateReport("Excel", image, timer.Elapsed));
    }

    /// <summary>Writes the range to a file and returns its fidelity report.</summary>
    public OfficeConversionReport SaveAsImage(string path, ExcelImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(resolved).Save(path, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Excel", result, timer.Elapsed);
    }

    /// <summary>Writes the range to a caller-owned stream and returns its fidelity report.</summary>
    public OfficeConversionReport SaveAsImage(Stream stream, ExcelImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(resolved).Save(stream, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Excel", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the range to a file and returns its fidelity report.</summary>
    public async Task<OfficeConversionReport> SaveAsImageAsync(string path,
        ExcelImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeOptions(options);
        OfficeImageExportResult result = await CreateImageExportOperation(resolved)
            .SaveAsync(path, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Excel", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the range to a caller-owned stream and returns its fidelity report.</summary>
    public async Task<OfficeConversionReport> SaveAsImageAsync(Stream stream,
        ExcelImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        ExcelImageExportOptions resolved = NormalizeOptions(options);
        OfficeImageExportResult result = await CreateImageExportOperation(resolved)
            .SaveAsync(stream, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Excel", result, timer.Elapsed);
    }

}
