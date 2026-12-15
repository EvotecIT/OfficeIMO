using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote;

public static partial class OneNoteImageExportExtensions {
    /// <summary>Renders the page in the format set by <see cref="OfficeImageExportOptions.Format"/>.</summary>
    public static OfficeImageExportResult ToImage(this OneNotePage page, OneNoteImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => page.ToImage(options, out report, cancellationToken));

    /// <summary>Renders the page and returns its immutable fidelity report.</summary>
    internal static OfficeImageExportResult ToImage(this OneNotePage page, OneNoteImageExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OneNoteImageExportOptions resolved = SnapshotOneNotePageImageOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(page, resolved).Export(cancellationToken);
        report = OfficeImageExportEvidence.CreateReport("OneNote", result, timer.Elapsed);
        return result;
    }

    /// <summary>Renders the page asynchronously and returns the encoded image with its fidelity report.</summary>
    public static async Task<OfficeConversionResult<OfficeImageExportResult>> ToImageAsync(this OneNotePage page,
        OneNoteImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OfficeImageExportResult image = await CreateImageExportOperation(page, SnapshotOneNotePageImageOptions(options))
            .ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<OfficeImageExportResult>(image, OfficeImageExportEvidence.CreateReport("OneNote", image, timer.Elapsed));
    }

    /// <summary>Writes the page to a file and returns its fidelity report.</summary>
    public static OfficeConversionReport SaveAsImage(this OneNotePage page, string path, OneNoteImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OneNoteImageExportOptions resolved = SnapshotOneNotePageImageOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(page, resolved).Save(path, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("OneNote", result, timer.Elapsed);
    }

    /// <summary>Writes the page to a caller-owned stream and returns its fidelity report.</summary>
    public static OfficeConversionReport SaveAsImage(this OneNotePage page, Stream stream, OneNoteImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OneNoteImageExportOptions resolved = SnapshotOneNotePageImageOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(page, resolved).Save(stream, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("OneNote", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the page to a file and returns its fidelity report.</summary>
    public static async Task<OfficeConversionReport> SaveAsImageAsync(this OneNotePage page, string path,
        OneNoteImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OneNoteImageExportOptions resolved = SnapshotOneNotePageImageOptions(options);
        OfficeImageExportResult result = await CreateImageExportOperation(page, resolved)
            .SaveAsync(path, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("OneNote", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the page to a caller-owned stream and returns its fidelity report.</summary>
    public static async Task<OfficeConversionReport> SaveAsImageAsync(this OneNotePage page, Stream stream,
        OneNoteImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OneNoteImageExportOptions resolved = SnapshotOneNotePageImageOptions(options);
        OfficeImageExportResult result = await CreateImageExportOperation(page, resolved)
            .SaveAsync(stream, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("OneNote", result, timer.Elapsed);
    }

    private static OneNoteImageExportOptions SnapshotOneNotePageImageOptions(OneNoteImageExportOptions? options) =>
        options?.Clone() ?? new OneNoteImageExportOptions();

    private static OfficeImageExportOperation<OneNoteImageExportOptions> CreateImageExportOperation(
        OneNotePage page, OneNoteImageExportOptions options) {
        ArgumentNullException.ThrowIfNull(page);
        if (options.PageSelector != null) {
            throw new ArgumentException("A single OneNote page has no pages to select; leave PageSelector null or export the section or notebook.",
                nameof(OfficeImageExportOptions.PageSelector));
        }
        return new OfficeImageExportOperation<OneNoteImageExportOptions>(options, options.Format, options.FileConflict,
            (_, effective) => OneNotePageImageRenderer.Render(page, effective),
            exportWithCancellation: (_, effective, token) => OneNotePageImageRenderer.Render(page, effective, cancellationToken: token));
    }
}
