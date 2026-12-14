using System.Diagnostics;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Core.Internal;

namespace OfficeIMO;

public static partial class OfficeOcrConversionExtensions {
    /// <summary>Renders a PDF as HTML.</summary>
    public static string ToHtml(this PdfOcrMergeResult source, PdfHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToHtml(options, out report, cancellationToken));

    /// <summary>Renders a PDF as HTML and returns its completed fidelity findings.</summary>
    internal static string ToHtml(this PdfOcrMergeResult source, PdfHtmlExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        PdfHtmlExportOptions effective = PdfHtmlExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = ReadOcrHtml(source, effective, cancellationToken);
        return OfficeConversionOutput.CompleteText(result.Value, CompleteHtml(result, effective, timer.Elapsed), effective, null, out report);
    }

    /// <summary>Returns HTML and its completed fidelity findings together.</summary>
    public static async Task<OfficeConversionResult<string>> ToHtmlAsync(this PdfOcrMergeResult source,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfHtmlExportOptions effective = PdfHtmlExportOptions.CreateEffective(options);
        return await Task.Run(() => {
            string value = source.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return new OfficeConversionResult<string>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    private static PdfHtmlConversionResult ReadOcrHtml(PdfOcrMergeResult source, PdfHtmlExportOptions options, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(source);
        token.ThrowIfCancellationRequested();
        source.RequireAcceptedOcrContent();
        return source.Document.ToHtmlResult(options, token);
    }

    private static OfficeConversionReport CompleteHtml(PdfHtmlConversionResult result, PdfHtmlExportOptions options,
        TimeSpan elapsed, string? path = null) {
        OfficeConversionReport report = PdfConversionEvidence.CreateReport("Pdf", new OfficeConversionReport[] { result.Report },
            path == null ? null : Path.GetFullPath(path), elapsed, result.Summary.RenderedPageCount, "Html");
        if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return report;
    }

    /// <summary>Writes UTF-8 HTML to a file and returns its completed conversion findings.</summary>
    public static OfficeConversionReport SaveAsHtml(this PdfOcrMergeResult source, string path,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfHtmlExportOptions effective = PdfHtmlExportOptions.CreateEffective(options, path);
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = ReadOcrHtml(source, effective, cancellationToken);
        OfficeConversionReport report = CompleteHtml(result, effective, timer.Elapsed, path);
        cancellationToken.ThrowIfCancellationRequested();
        report = OfficeConversionOutput.SaveHtml(report, path, OfficeConversionOutput.Text(result.Value), effective.DocumentOutput, effective, cancellationToken);
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Writes UTF-8 HTML to a file and returns its completed conversion findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this PdfOcrMergeResult source, string path,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfHtmlExportOptions effective = PdfHtmlExportOptions.CreateEffective(options, path);
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = await Task.Run(() => ReadOcrHtml(source, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        OfficeConversionReport report = CompleteHtml(result, effective, timer.Elapsed, path);
        cancellationToken.ThrowIfCancellationRequested();
        report = await OfficeConversionOutput.SaveHtmlAsync(report, path, OfficeConversionOutput.Text(result.Value), effective.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Writes UTF-8 HTML to a caller-owned stream and returns its completed conversion findings.</summary>
    public static OfficeConversionReport SaveAsHtml(this PdfOcrMergeResult source, Stream stream,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfHtmlExportOptions effective = PdfHtmlExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = ReadOcrHtml(source, effective, cancellationToken);
        OfficeConversionReport report = CompleteHtml(result, effective, timer.Elapsed, null);
        cancellationToken.ThrowIfCancellationRequested();
        report = OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(result.Value), effective, cancellationToken);
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Writes UTF-8 HTML to a caller-owned stream and returns its completed conversion findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this PdfOcrMergeResult source, Stream stream,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfHtmlExportOptions effective = PdfHtmlExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = await Task.Run(() => ReadOcrHtml(source, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        OfficeConversionReport report = CompleteHtml(result, effective, timer.Elapsed, null);
        cancellationToken.ThrowIfCancellationRequested();
        report = await OfficeConversionOutput.SaveAsync(report, stream, OfficeConversionOutput.Text(result.Value), effective, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }
}
