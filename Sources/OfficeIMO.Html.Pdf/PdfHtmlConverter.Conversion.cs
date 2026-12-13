using System.Diagnostics;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

public static partial class PdfHtmlConverterExtensions {
    private static readonly Encoding HtmlUtf8 = new UTF8Encoding(false);

    /// <summary>Renders a PDF as HTML.</summary>
    public static string ToHtml(this PdfDocument document, PdfHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) => document.ToHtml(options, out _, cancellationToken);

    /// <summary>Renders a PDF as HTML and returns its completed fidelity findings.</summary>
    public static string ToHtml(this PdfDocument document, PdfHtmlExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        PdfHtmlExportOptions effective = CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = document.ToHtmlResult(effective, cancellationToken);
        report = CompleteHtml(result, effective, timer.Elapsed);
        return result.Value;
    }

    /// <summary>Returns HTML and its completed fidelity findings together.</summary>
    public static async Task<OfficeConversionResult<string>> ToHtmlAsync(this PdfDocument document,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfHtmlExportOptions effective = CreateEffective(options);
        return await Task.Run(() => {
            string value = document.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return new OfficeConversionResult<string>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    private static PdfHtmlExportOptions CreateEffective(PdfHtmlExportOptions? options, string? path = null) {
        PdfHtmlExportOptions effective = (options ?? new PdfHtmlExportOptions()).Clone();
        effective.Validate();
        OfficeHtmlStylesheetFile.Bind(effective.DocumentOutput, path, effective.FileConflict);
        return effective;
    }

    private static OfficeConversionReport CompleteHtml(PdfHtmlConversionResult result, PdfHtmlExportOptions options,
        TimeSpan elapsed, string? path = null) {
        OfficeConversionReport report = PdfConversionEvidence.CreateReport("Pdf", new OfficeConversionReport[] { result.Report },
            path == null ? null : Path.GetFullPath(path), elapsed, result.Summary.RenderedPageCount, "Html");
        if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return report;
    }

    private static byte[] EncodeHtml(string html, PdfHtmlExportOptions options) {
        byte[] bytes = HtmlUtf8.GetBytes(html);
        if (bytes.LongLength > options.MaxOutputBytes) {
            throw new InvalidDataException("The HTML output is " + bytes.LongLength.ToString(System.Globalization.CultureInfo.InvariantCulture)
                + " bytes, more than MaxOutputBytes (" + options.MaxOutputBytes.ToString(System.Globalization.CultureInfo.InvariantCulture) + ") allows.");
        }
        return bytes;
    }

    /// <summary>Writes UTF-8 HTML to a file and returns its completed conversion findings.</summary>
    public static OfficeConversionReport SaveAsHtml(this PdfDocument document, string path,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfHtmlExportOptions effective = CreateEffective(options, path);
        string fullPath = Path.GetFullPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(options));
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = document.ToHtmlResult(effective, cancellationToken);
        OfficeConversionReport report = CompleteHtml(result, effective, timer.Elapsed, path);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = EncodeHtml(result.Value, effective);
        OfficeConversionFailures.Run(report, () => OfficeFileCommit.WriteAllBytes(fullPath, bytes, conflict));
        OfficeConversionFailures.Run(report, () => OfficeHtmlStylesheetFile.Write(effective.DocumentOutput, effective, cancellationToken));
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Writes UTF-8 HTML to a file and returns its completed conversion findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this PdfDocument document, string path,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfHtmlExportOptions effective = CreateEffective(options, path);
        string fullPath = Path.GetFullPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(options));
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = await Task.Run(() => document.ToHtmlResult(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        OfficeConversionReport report = CompleteHtml(result, effective, timer.Elapsed, path);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = EncodeHtml(result.Value, effective);
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeFileCommit.WriteAllBytesAsync(fullPath, bytes, conflict, cancellationToken)).ConfigureAwait(false);
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeHtmlStylesheetFile.WriteAsync(effective.DocumentOutput, effective, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Writes UTF-8 HTML to a caller-owned stream and returns its completed conversion findings.</summary>
    public static OfficeConversionReport SaveAsHtml(this PdfDocument document, Stream stream,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        PdfHtmlExportOptions effective = CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = document.ToHtmlResult(effective, cancellationToken);
        OfficeConversionReport report = CompleteHtml(result, effective, timer.Elapsed, null);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = EncodeHtml(result.Value, effective);
        OfficeConversionFailures.Run(report, () => OfficeStreamWriter.WriteAllBytes(stream, bytes));
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Writes UTF-8 HTML to a caller-owned stream and returns its completed conversion findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this PdfDocument document, Stream stream,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        PdfHtmlExportOptions effective = CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = await Task.Run(() => document.ToHtmlResult(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        OfficeConversionReport report = CompleteHtml(result, effective, timer.Elapsed, null);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = EncodeHtml(result.Value, effective);
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeStreamWriter.WriteAllBytesAsync(stream, bytes, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }
}
