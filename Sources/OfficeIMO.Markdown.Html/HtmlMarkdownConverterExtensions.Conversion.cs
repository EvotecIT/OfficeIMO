using System.Diagnostics;
using OfficeIMO.Html;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Markdown.Html;

public static partial class HtmlMarkdownConverterExtensions {
    /// <summary>Converts prepared HTML to a Markdown document.</summary>
    public static MarkdownDocument ToMarkdown(this HtmlConversionDocument document, HtmlMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToMarkdown(options, out report, cancellationToken));
    /// <summary>Converts prepared HTML to Markdown with completed-stage findings.</summary>
    internal static MarkdownDocument ToMarkdown(this HtmlConversionDocument document, HtmlMarkdownExportOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        HtmlMarkdownExportOptions effective = HtmlMarkdownExportOptions.CreateEffective(options);
        var result = ConvertToMarkdownWithEvidence(document, effective, cancellationToken);
        report = HtmlConversionEvidence.CreateReport("Html", "Markdown", result.Report.NativeDiagnostics, timer.Elapsed);
        if (effective.LossPolicy == OfficeLossPolicy.Fail && report.HasLoss) { result.Value.Dispose(); report.ThrowIfLoss(); }
        return result.RequireValue();
    }
    /// <summary>Converts HTML to Markdown and returns the model and report together.</summary>
    public static async Task<OfficeConversionResult<MarkdownDocument>> ToMarkdownAsync(this HtmlConversionDocument document, HtmlMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = HtmlMarkdownExportOptions.CreateEffective(options);
        return await Task.Run(() => { var value = document.ToMarkdown(options, out var report, cancellationToken); try { cancellationToken.ThrowIfCancellationRequested(); }
            catch { value.Dispose(); throw; }
            return new OfficeConversionResult<MarkdownDocument>(value, report); }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Saves converted Markdown with completed-stage findings.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this HtmlConversionDocument document, string path, HtmlMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = HtmlMarkdownExportOptions.CreateEffective(options);
        using MarkdownDocument value = document.ToMarkdown(options, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(options.Output, cancellationToken));
        return OfficeConversionOutput.Save(report, path, bytes, options, cancellationToken);
    }

    /// <summary>Saves converted Markdown with completed-stage findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this HtmlConversionDocument document, string path, HtmlMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = HtmlMarkdownExportOptions.CreateEffective(options);
        using MarkdownDocument value = document.ToMarkdown(options, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(options.Output, cancellationToken));
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Saves converted Markdown with completed-stage findings.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this HtmlConversionDocument document, Stream stream, HtmlMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = HtmlMarkdownExportOptions.CreateEffective(options);
        using MarkdownDocument value = document.ToMarkdown(options, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(options.Output, cancellationToken));
        return OfficeConversionOutput.Save(report, stream, bytes, options, cancellationToken);
    }

    /// <summary>Saves converted Markdown with completed-stage findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this HtmlConversionDocument document, Stream stream, HtmlMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = HtmlMarkdownExportOptions.CreateEffective(options);
        using MarkdownDocument value = document.ToMarkdown(options, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(options.Output, cancellationToken));
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, options, cancellationToken).ConfigureAwait(false);
    }
}
