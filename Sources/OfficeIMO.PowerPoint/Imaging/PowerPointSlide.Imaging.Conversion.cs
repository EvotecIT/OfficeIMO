using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint;

public partial class PowerPointSlide {
    /// <summary>Renders the slide using the encoding in <see cref="OfficeImageExportOptions.Format"/>.</summary>
    public OfficeImageExportResult ToImage(PowerPointImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ToImage(options, out report, cancellationToken));

    /// <summary>Renders the slide and returns its immutable fidelity report.</summary>
    internal OfficeImageExportResult ToImage(PowerPointImageExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = CreateImageExportOperation(options).Export(cancellationToken);
        report = OfficeImageExportEvidence.CreateReport("PowerPoint", result, timer.Elapsed);
        return result;
    }

    /// <summary>Renders the slide asynchronously and returns the encoded image with its fidelity report.</summary>
    public async Task<OfficeConversionResult<OfficeImageExportResult>> ToImageAsync(PowerPointImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = await CreateImageExportOperation(options)
            .ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<OfficeImageExportResult>(result,
            OfficeImageExportEvidence.CreateReport("PowerPoint", result, timer.Elapsed));
    }

    /// <summary>Writes the slide to a file and returns its fidelity report.</summary>
    public OfficeConversionReport SaveAsImage(string path, PowerPointImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = CreateImageExportOperation(options).Save(path, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("PowerPoint", result, timer.Elapsed);
    }

    /// <summary>Writes the slide to a caller-owned stream and returns its fidelity report.</summary>
    public OfficeConversionReport SaveAsImage(Stream stream, PowerPointImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = CreateImageExportOperation(options).Save(stream, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("PowerPoint", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the slide to a file and returns its fidelity report.</summary>
    public async Task<OfficeConversionReport> SaveAsImageAsync(string path,
        PowerPointImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = await CreateImageExportOperation(options)
            .SaveAsync(path, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("PowerPoint", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the slide to a caller-owned stream and returns its fidelity report.</summary>
    public async Task<OfficeConversionReport> SaveAsImageAsync(Stream stream,
        PowerPointImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = await CreateImageExportOperation(options)
            .SaveAsync(stream, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("PowerPoint", result, timer.Elapsed);
    }

}
