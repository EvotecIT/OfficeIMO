using System.Diagnostics;
using System.Text;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Core.Internal;

namespace OfficeIMO;

public static partial class OfficeOcrConversionExtensions {
    /// <summary>Renders a PDF as HTML.</summary>
    public static string ToHtml(this PdfOcrMergeResult source, PdfHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) => source.ToHtml(options, out _, cancellationToken);

    /// <summary>Renders a PDF as HTML and returns its completed fidelity findings.</summary>
    public static string ToHtml(this PdfOcrMergeResult source, PdfHtmlExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = ReadOcrHtml(source, options, cancellationToken);
        report = CompleteHtml(result, options, timer.Elapsed);
        return result.Value;
    }

    /// <summary>Returns HTML and its completed fidelity findings together.</summary>
    public static async Task<OfficeConversionResult<string>> ToHtmlAsync(this PdfOcrMergeResult source,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = (options ?? new PdfHtmlExportOptions()).Clone();
        return await Task.Run(() => {
            string value = source.ToHtml(options, out OfficeConversionReport report, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return new OfficeConversionResult<string>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    private static PdfHtmlConversionResult ReadOcrHtml(PdfOcrMergeResult source, PdfHtmlExportOptions? options, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(source);
        token.ThrowIfCancellationRequested();
        source.RequireAcceptedOcrContent();
        return source.Document.ToHtmlResult(options, token);
    }

    private static OfficeConversionReport CompleteHtml(PdfHtmlConversionResult result, PdfHtmlExportOptions? options,
        TimeSpan elapsed, string? path = null) {
        OfficeConversionReport report = PdfConversionEvidence.CreateReport("Pdf", new OfficeConversionReport[] { result.Report },
            path == null ? null : Path.GetFullPath(path), elapsed, result.Summary.RenderedPageCount, "Html");
        if (options?.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return report;
    }

    /// <summary>Writes UTF-8 HTML to a file and returns its completed conversion findings.</summary>
    public static OfficeConversionReport SaveAsHtml(this PdfOcrMergeResult source, string path,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = (options ?? new PdfHtmlExportOptions()).Clone();
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = ReadOcrHtml(source, options, cancellationToken);
        OfficeConversionReport report = CompleteHtml(result, options, timer.Elapsed, path);
        cancellationToken.ThrowIfCancellationRequested();
        global::OfficeIMO.Core.Internal.OfficeConversionFailures.Run(report, () => global::OfficeIMO.Core.Internal.OfficeBoundedDocumentSave.ToPath(path, output => { byte[] html = new UTF8Encoding(false).GetBytes(result.Value); output.Write(html, 0, html.Length); }, options, cancellationToken));
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Writes UTF-8 HTML to a file and returns its completed conversion findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this PdfOcrMergeResult source, string path,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = (options ?? new PdfHtmlExportOptions()).Clone();
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = await Task.Run(() => ReadOcrHtml(source, options, cancellationToken), cancellationToken).ConfigureAwait(false);
        OfficeConversionReport report = CompleteHtml(result, options, timer.Elapsed, path);
        cancellationToken.ThrowIfCancellationRequested();
        await global::OfficeIMO.Core.Internal.OfficeConversionFailures.RunAsync(report, () => global::OfficeIMO.Core.Internal.OfficeBoundedDocumentSave.ToPathAsync(path, output => { byte[] html = new UTF8Encoding(false).GetBytes(result.Value); output.Write(html, 0, html.Length); }, options, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Writes UTF-8 HTML to a caller-owned stream and returns its completed conversion findings.</summary>
    public static OfficeConversionReport SaveAsHtml(this PdfOcrMergeResult source, Stream stream,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = (options ?? new PdfHtmlExportOptions()).Clone();
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = ReadOcrHtml(source, options, cancellationToken);
        OfficeConversionReport report = CompleteHtml(result, options, timer.Elapsed, null);
        cancellationToken.ThrowIfCancellationRequested();
        global::OfficeIMO.Core.Internal.OfficeConversionFailures.Run(report, () => global::OfficeIMO.Core.Internal.OfficeBoundedDocumentSave.ToStream(stream, output => { byte[] html = new UTF8Encoding(false).GetBytes(result.Value); output.Write(html, 0, html.Length); }, options, cancellationToken));
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Writes UTF-8 HTML to a caller-owned stream and returns its completed conversion findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this PdfOcrMergeResult source, Stream stream,
        PdfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = (options ?? new PdfHtmlExportOptions()).Clone();
        var timer = Stopwatch.StartNew();
        PdfHtmlConversionResult result = await Task.Run(() => ReadOcrHtml(source, options, cancellationToken), cancellationToken).ConfigureAwait(false);
        OfficeConversionReport report = CompleteHtml(result, options, timer.Elapsed, null);
        cancellationToken.ThrowIfCancellationRequested();
        await global::OfficeIMO.Core.Internal.OfficeConversionFailures.RunAsync(report, () => global::OfficeIMO.Core.Internal.OfficeBoundedDocumentSave.ToStreamAsync(stream, output => { byte[] html = new UTF8Encoding(false).GetBytes(result.Value); output.Write(html, 0, html.Length); }, options, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Html", report.OutputPath, report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }
}
