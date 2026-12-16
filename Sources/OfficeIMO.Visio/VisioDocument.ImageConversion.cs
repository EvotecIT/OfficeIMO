using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

public static partial class VisioImageExportExtensions {
    /// <summary>
    /// Renders one page in the format set by <see cref="OfficeImageExportOptions.Format"/>: the first page, or the one page
    /// <see cref="OfficeImageExportOptions.PageSelector"/> selects by number or name.
    /// </summary>
    public static OfficeImageExportResult ToImage(this VisioDocument document, VisioImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToImage(options, out report, cancellationToken));

    /// <summary>Renders the selected page and returns its fidelity report.</summary>
    internal static OfficeImageExportResult ToImage(this VisioDocument document, VisioImageExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = CreateImageExportOperation(document, options).Export(cancellationToken);
        report = OfficeImageExportEvidence.CreateReport("Visio", result, timer.Elapsed);
        return result;
    }

    /// <summary>Renders the selected page asynchronously and returns the encoded image with its fidelity report.</summary>
    public static async Task<OfficeConversionResult<OfficeImageExportResult>> ToImageAsync(this VisioDocument document,
        VisioImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult image = await CreateImageExportOperation(document, options).ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<OfficeImageExportResult>(image, OfficeImageExportEvidence.CreateReport("Visio", image, timer.Elapsed));
    }

    /// <summary>Writes the selected page to a file and returns its fidelity report.</summary>
    public static OfficeConversionReport SaveAsImage(this VisioDocument document, string path, VisioImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = CreateImageExportOperation(document, options).Save(path, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Visio", result, timer.Elapsed);
    }

    /// <summary>Writes the selected page to a caller-owned stream and returns its fidelity report.</summary>
    public static OfficeConversionReport SaveAsImage(this VisioDocument document, Stream stream, VisioImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = CreateImageExportOperation(document, options).Save(stream, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Visio", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the selected page to a file and returns its fidelity report.</summary>
    public static async Task<OfficeConversionReport> SaveAsImageAsync(this VisioDocument document, string path,
        VisioImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = await CreateImageExportOperation(document, options)
            .SaveAsync(path, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Visio", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the selected page to a caller-owned stream and returns its fidelity report.</summary>
    public static async Task<OfficeConversionReport> SaveAsImageAsync(this VisioDocument document, Stream stream,
        VisioImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult result = await CreateImageExportOperation(document, options)
            .SaveAsync(stream, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Visio", result, timer.Elapsed);
    }

    private static OfficeImageExportOperation<VisioImageExportOptions> CreateImageExportOperation(
        VisioDocument document, VisioImageExportOptions? options) {
        ArgumentNullException.ThrowIfNull(document);
        VisioImageExportOptions snapshot = options?.Clone() ?? new VisioImageExportOptions();
        return new OfficeImageExportOperation<VisioImageExportOptions>(snapshot, snapshot.Format, snapshot.FileConflict,
            (_, effective) => RenderSelectedPage(document, effective, CancellationToken.None),
            exportWithCancellation: (_, effective, token) => RenderSelectedPage(document, effective, token));
    }
}
