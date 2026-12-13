using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting;

/// <summary>What a writer produced: the number of pages, sections, datasets or rows, and the differences it had to accept.</summary>
internal readonly record struct ReportWritten(long Items, IEnumerable<OfficeDiagnostic>? Diagnostics = null);

/// <summary>The steps every report output shares: evaluate, write into a bounded buffer, apply the loss policy, then commit.</summary>
internal static class ReportExporter {
    internal static OfficeConversionReport Save(ReportDocument report, string path, ReportData? data, OfficeOutputOptions options,
        ReportOutputs output, string target, Func<ReportResult, Stream, CancellationToken, ReportWritten> write, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string destination = Path.GetFullPath(path);
        var (bytes, conversion) = Build(report, data, options, output, target, write, token);
        Saving(options, destination);
        token.ThrowIfCancellationRequested();
        string written = OfficeImageExportPath.CommitAllBytes(destination, bytes, options.FileConflict);
        return Complete(options, conversion.WithOutputPath(written), bytes);
    }

    internal static async Task<OfficeConversionReport> SaveAsync(ReportDocument report, string path, ReportData? data, OfficeOutputOptions options,
        ReportOutputs output, string target, Func<ReportResult, Stream, CancellationToken, ReportWritten> write, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string destination = Path.GetFullPath(path);
        // Layout and rendering are processor work. An asynchronous save must not hold the calling thread, such as a user interface.
        var (bytes, conversion) = await Task.Run(() => Build(report, data, options, output, target, write, token), token).ConfigureAwait(false);
        Saving(options, destination);
        string written = await OfficeImageExportPath.CommitAllBytesAsync(destination, bytes, options.FileConflict, token).ConfigureAwait(false);
        return Complete(options, conversion.WithOutputPath(written), bytes);
    }

    internal static OfficeConversionReport Save(ReportDocument report, Stream destination, ReportData? data, OfficeOutputOptions options,
        ReportOutputs output, string target, Func<ReportResult, Stream, CancellationToken, ReportWritten> write, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        var (bytes, conversion) = Build(report, data, options, output, target, write, token);
        Saving(options, null);
        OfficeStreamWriter.WriteAllBytesWithCancellation(destination, bytes, token);
        return Complete(options, conversion, bytes);
    }

    internal static async Task<OfficeConversionReport> SaveAsync(ReportDocument report, Stream destination, ReportData? data, OfficeOutputOptions options,
        ReportOutputs output, string target, Func<ReportResult, Stream, CancellationToken, ReportWritten> write, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        var (bytes, conversion) = await Task.Run(() => Build(report, data, options, output, target, write, token), token).ConfigureAwait(false);
        Saving(options, null);
        await OfficeStreamWriter.WriteAllBytesAsync(destination, bytes, token).ConfigureAwait(false);
        return Complete(options, conversion, bytes);
    }

    /// <summary>Combines the differences known from the layout with the ones found while writing, listing each one once.</summary>
    internal static OfficeDiagnostic[] Merge(ReportResult result, ReportOutputs output, IEnumerable<OfficeDiagnostic>? written) {
        var merged = new List<OfficeDiagnostic>();
        var seen = new HashSet<(string, string?, string)>();
        foreach (var diagnostic in result.LossesFor(output).Concat(written ?? Enumerable.Empty<OfficeDiagnostic>())) {
            if (seen.Add((diagnostic.Code, diagnostic.Location, diagnostic.Message))) merged.Add(diagnostic);
        }
        return merged.ToArray();
    }

    /// <summary>Evaluates the report for one output and stops early when the layout alone already breaks the loss policy.</summary>
    internal static ReportResult Evaluate(ReportDocument report, ReportData? data, OfficeOutputOptions options, ReportOutputs output,
        string target, CancellationToken token) {
        options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Rendering, 0));
        var result = report.Evaluate(output, data, options.Culture, token);
        if (options.LossPolicy == OfficeLossPolicy.Fail) {
            new OfficeConversionReport("Report", target, diagnostics: Merge(result, output, null)).ThrowIfLoss();
        }
        return result;
    }

    private static (byte[] Bytes, OfficeConversionReport Report) Build(ReportDocument report, ReportData? data, OfficeOutputOptions options,
        ReportOutputs output, string target, Func<ReportResult, Stream, CancellationToken, ReportWritten> write, CancellationToken token) {
        var timer = Stopwatch.StartNew();
        var result = Evaluate(report, data, options, output, target, token);
        using var buffer = new OfficeBoundedMemoryStream(Math.Min(options.MaxOutputBytes, int.MaxValue));
        var written = write(result, buffer, token);
        token.ThrowIfCancellationRequested();
        var conversion = new OfficeConversionReport("Report", target, null, written.Items, timer.Elapsed, Merge(result, output, written.Diagnostics));
        if (options.LossPolicy == OfficeLossPolicy.Fail) conversion.ThrowIfLoss();
        return (buffer.ToArray(), conversion);
    }

    private static void Saving(OfficeOutputOptions options, string? path) =>
        options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Saving, 0, 1, destinationPath: path));

    private static OfficeConversionReport Complete(OfficeOutputOptions options, OfficeConversionReport report, byte[] bytes) {
        options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, 1, 1, destinationPath: report.OutputPath,
            completedBytes: bytes.LongLength));
        return report;
    }
}
