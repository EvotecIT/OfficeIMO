using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

public static partial class VisioImageExportExtensions {
    /// <summary>Renders the page in the format set by <see cref="OfficeImageExportOptions.Format"/>.</summary>
    public static OfficeImageExportResult ToImage(this VisioPage page, VisioImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => page.ToImage(options, out report, cancellationToken));

    /// <summary>Renders the page and returns its fidelity report.</summary>
    internal static OfficeImageExportResult ToImage(this VisioPage page, VisioImageExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = CreateImageExportOperation(page, options).Export(cancellationToken);
        report = OfficeImageExportEvidence.CreateReport("Visio", result, timer.Elapsed);
        return result;
    }

    /// <summary>Renders the page asynchronously and returns the encoded image with its fidelity report.</summary>
    public static async Task<OfficeConversionResult<OfficeImageExportResult>> ToImageAsync(this VisioPage page,
        VisioImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult image = await CreateImageExportOperation(page, options).ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<OfficeImageExportResult>(image, OfficeImageExportEvidence.CreateReport("Visio", image, timer.Elapsed));
    }

    /// <summary>Writes the page to a file and returns its fidelity report.</summary>
    public static OfficeConversionReport SaveAsImage(this VisioPage page, string path, VisioImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = CreateImageExportOperation(page, options).Save(path, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Visio", result, timer.Elapsed);
    }

    /// <summary>Writes the page to a caller-owned stream and returns its fidelity report.</summary>
    public static OfficeConversionReport SaveAsImage(this VisioPage page, Stream stream, VisioImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = CreateImageExportOperation(page, options).Save(stream, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Visio", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the page to a file and returns its fidelity report.</summary>
    public static async Task<OfficeConversionReport> SaveAsImageAsync(this VisioPage page, string path,
        VisioImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = await CreateImageExportOperation(page, options)
            .SaveAsync(path, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Visio", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the page to a caller-owned stream and returns its fidelity report.</summary>
    public static async Task<OfficeConversionReport> SaveAsImageAsync(this VisioPage page, Stream stream,
        VisioImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = await CreateImageExportOperation(page, options)
            .SaveAsync(stream, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Visio", result, timer.Elapsed);
    }

    private static OfficeImageExportOperation<VisioImageExportOptions> CreateImageExportOperation(
        VisioPage page, VisioImageExportOptions? options) {
        ArgumentNullException.ThrowIfNull(page);
        VisioImageExportOptions snapshot = options?.Clone() ?? new VisioImageExportOptions();
        return new OfficeImageExportOperation<VisioImageExportOptions>(snapshot, snapshot.Format, snapshot.FileConflict,
            (_, effective) => RenderPage(page, effective, CancellationToken.None),
            exportWithCancellation: (_, effective, token) => RenderPage(page, effective, token));
    }
}
