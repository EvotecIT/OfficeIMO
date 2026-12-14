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

    /// <summary>Renders the range with cancellation and returns the encoded image and its diagnostics.</summary>
    public Task<OfficeImageExportResult> ToImageAsync(ExcelImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImageAsync(options, "Excel", async () => {
            cancellationToken.ThrowIfCancellationRequested();
            ExcelImageExportOptions resolved = NormalizeOptions(options);
            return await CreateImageExportOperation(resolved).ExportAsync(cancellationToken).ConfigureAwait(false);
        });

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
