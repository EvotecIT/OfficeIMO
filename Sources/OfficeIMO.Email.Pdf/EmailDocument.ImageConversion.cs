using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.Email;

public static partial class EmailImageExportExtensions {
    /// <summary>Renders the page <see cref="OfficeImageExportOptions.PageSelector"/> picks (the first page when it is null) using the encoding in <see cref="OfficeImageExportOptions.Format"/>.</summary>
    public static OfficeImageExportResult ToImage(this EmailDocument document, EmailImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToImage(options, out report, cancellationToken));

    /// <summary>Renders the selected page and returns its immutable fidelity report.</summary>
    internal static OfficeImageExportResult ToImage(this EmailDocument document, EmailImageExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        EmailImageExportOptions resolved = SnapshotEmailDocumentImageOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(document, resolved).Export(cancellationToken);
        report = OfficeImageExportEvidence.CreateReport("Email", result, timer.Elapsed);
        return result;
    }

    /// <summary>Asynchronously renders the selected page and returns the encoded image with its fidelity report.</summary>
    public static async Task<OfficeConversionResult<OfficeImageExportResult>> ToImageAsync(this EmailDocument document,
        EmailImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        EmailImageExportOptions resolved = SnapshotEmailDocumentImageOptions(options);
        OfficeImageExportResult result = await CreateImageExportOperation(document, resolved)
            .ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<OfficeImageExportResult>(result,
            OfficeImageExportEvidence.CreateReport("Email", result, timer.Elapsed));
    }

    /// <summary>Writes the selected page to a file and returns its fidelity report.</summary>
    public static OfficeConversionReport SaveAsImage(this EmailDocument document, string path, EmailImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        EmailImageExportOptions resolved = SnapshotEmailDocumentImageOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(document, resolved).Save(path, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Email", result, timer.Elapsed);
    }

    /// <summary>Writes the selected page to a caller-owned stream and returns its fidelity report.</summary>
    public static OfficeConversionReport SaveAsImage(this EmailDocument document, Stream stream, EmailImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        EmailImageExportOptions resolved = SnapshotEmailDocumentImageOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(document, resolved).Save(stream, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Email", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the selected page to a file and returns its fidelity report.</summary>
    public static async Task<OfficeConversionReport> SaveAsImageAsync(this EmailDocument document, string path,
        EmailImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        EmailImageExportOptions resolved = SnapshotEmailDocumentImageOptions(options);
        OfficeImageExportResult result = await CreateImageExportOperation(document, resolved)
            .SaveAsync(path, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Email", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the selected page to a caller-owned stream and returns its fidelity report.</summary>
    public static async Task<OfficeConversionReport> SaveAsImageAsync(this EmailDocument document, Stream stream,
        EmailImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        EmailImageExportOptions resolved = SnapshotEmailDocumentImageOptions(options);
        OfficeImageExportResult result = await CreateImageExportOperation(document, resolved)
            .SaveAsync(stream, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Email", result, timer.Elapsed);
    }

    private static EmailImageExportOptions SnapshotEmailDocumentImageOptions(EmailImageExportOptions? options) =>
        options?.Clone() ?? new EmailImageExportOptions();

    private static OfficeImageExportOperation<EmailImageExportOptions> CreateImageExportOperation(
        EmailDocument document, EmailImageExportOptions options) {
        ArgumentNullException.ThrowIfNull(document);
        return new OfficeImageExportOperation<EmailImageExportOptions>(options, options.Format, options.FileConflict,
            (_, effective) => RenderImage(document, effective, CancellationToken.None),
            exportWithCancellation: (_, effective, token) => RenderImage(document, effective, token),
            exportAsync: (_, effective, token) => RenderImageAsync(document, effective, token));
    }
}
