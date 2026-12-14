using System.Diagnostics;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

public static partial class PdfHtmlConverterExtensions {
    private static readonly Encoding HtmlUtf8 = new UTF8Encoding(false);

    /// <summary>Renders a PDF as HTML.</summary>
    public static string ToHtml(this PdfDocument document, PdfHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToHtml(options, out report, cancellationToken));

    /// <summary>Renders a PDF as HTML and returns its completed fidelity findings.</summary>
    internal static string ToHtml(this PdfDocument document, PdfHtmlExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        PdfHtmlExportOptions effective = PdfHtmlExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = document.ToHtmlResult(effective, cancellationToken);
        return OfficeConversionOutput.CompleteText(result.Value, CompleteHtml(result, effective, timer.Elapsed), effective, HtmlUtf8, out report);
    }

    /// <summary>Returns HTML and its completed fidelity findings together.</summary>
    public static async Task<OfficeConversionResult<string>> ToHtmlAsync(this PdfDocument document,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfHtmlExportOptions effective = PdfHtmlExportOptions.CreateEffective(options);
        return await Task.Run(() => {
            string value = document.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return new OfficeConversionResult<string>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    private static OfficeConversionReport CompleteHtml(PdfHtmlConversionResult result, PdfHtmlExportOptions options,
        TimeSpan elapsed, string? path = null) {
        OfficeConversionReport report = PdfConversionEvidence.CreateReport("Pdf", new OfficeConversionReport[] { result.Report },
            path == null ? null : Path.GetFullPath(path), elapsed, result.Summary.RenderedPageCount, "Html");
        if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return report;
    }


    /// <summary>Writes UTF-8 HTML to a file and returns its completed conversion findings.</summary>
    public static OfficeConversionReport SaveAsHtml(this PdfDocument document, string path,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfHtmlExportOptions effective = PdfHtmlExportOptions.CreateEffective(options, path);
        string fullPath = Path.GetFullPath(path);
        OfficeFileCommit.ForSave(effective.FileConflict, nameof(options));
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = document.ToHtmlResult(effective, cancellationToken);
        OfficeConversionReport report = CompleteHtml(result, effective, timer.Elapsed, path);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(report, () => OfficeOutputBytes.Check(HtmlUtf8.GetBytes(result.Value), effective));
        report = OfficeConversionOutput.SaveHtml(report, fullPath, bytes, effective.DocumentOutput, effective, cancellationToken);
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Writes UTF-8 HTML to a file and returns its completed conversion findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this PdfDocument document, string path,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfHtmlExportOptions effective = PdfHtmlExportOptions.CreateEffective(options, path);
        string fullPath = Path.GetFullPath(path);
        OfficeFileCommit.ForSave(effective.FileConflict, nameof(options));
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = await Task.Run(() => document.ToHtmlResult(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        OfficeConversionReport report = CompleteHtml(result, effective, timer.Elapsed, path);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(report, () => OfficeOutputBytes.Check(HtmlUtf8.GetBytes(result.Value), effective));
        report = await OfficeConversionOutput.SaveHtmlAsync(report, fullPath, bytes, effective.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Writes UTF-8 HTML to <paramref name="stream"/> as a save to <paramref name="destinationPath"/> would, with its stylesheet handed to the current conversion sidecars.</summary>
    internal static async Task<OfficeConversionReport> SaveAsHtmlForDestinationAsync(PdfDocument document, Stream stream, string destinationPath,
        PdfHtmlExportOptions? options, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        PdfHtmlExportOptions effective = PdfHtmlExportOptions.CreateEffective(options, destinationPath);
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = await Task.Run(() => document.ToHtmlResult(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        OfficeConversionReport report = CompleteHtml(result, effective, timer.Elapsed, null);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(report, () => OfficeOutputBytes.Check(HtmlUtf8.GetBytes(result.Value), effective));
        report = await OfficeConversionOutput.SaveHtmlForDestinationAsync(report, stream, bytes, effective.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Writes UTF-8 HTML to a caller-owned stream and returns its completed conversion findings.</summary>
    public static OfficeConversionReport SaveAsHtml(this PdfDocument document, Stream stream,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        PdfHtmlExportOptions effective = PdfHtmlExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = document.ToHtmlResult(effective, cancellationToken);
        OfficeConversionReport report = CompleteHtml(result, effective, timer.Elapsed, null);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(report, () => OfficeOutputBytes.Check(HtmlUtf8.GetBytes(result.Value), effective));
        OfficeConversionFailures.Run(report, () => OfficeStreamWriter.WriteAllBytes(stream, bytes, cancellationToken));
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Writes UTF-8 HTML to a caller-owned stream and returns its completed conversion findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this PdfDocument document, Stream stream,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        PdfHtmlExportOptions effective = PdfHtmlExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = await Task.Run(() => document.ToHtmlResult(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        OfficeConversionReport report = CompleteHtml(result, effective, timer.Elapsed, null);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(report, () => OfficeOutputBytes.Check(HtmlUtf8.GetBytes(result.Value), effective));
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeStreamWriter.WriteAllBytesAsync(stream, bytes, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }
}
