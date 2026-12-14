using OfficeIMO.Core.Internal;
using OfficeIMO.Markdown.Html;
using OfficeIMO.Markdown;

namespace OfficeIMO.Chm;

/// <summary>Converts compiled help through the canonical HTML-to-Markdown engine.</summary>
public static class ChmMarkdownConverterExtensions {
    /// <summary>Exports selected topics in book order as an editable Markdown document.</summary>
    public static MarkdownDocument ToMarkdown(this ChmDocument document, ChmMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToMarkdown(options, out report, cancellationToken));

    /// <summary>Exports selected topics and returns topic, projection and Markdown findings.</summary>
    internal static MarkdownDocument ToMarkdown(this ChmDocument document, ChmMarkdownExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        ChmMarkdownExportOptions effective = ChmMarkdownExportOptions.CreateEffective(options);
        var (value, _, source) = Convert(document, effective, cancellationToken);
        return OfficeConversionOutput.Complete(value, source, effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    /// <summary>Exports selected topics with the report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<MarkdownDocument>> ToMarkdownAsync(this ChmDocument document,
        ChmMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = options?.Clone();
        return OfficeConversionOutput.RunAsync(() => (document.ToMarkdown(options, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes UTF-8 Markdown to a path and returns the report.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this ChmDocument document, string path, ChmMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ChmMarkdownExportOptions effective = ChmMarkdownExportOptions.CreateEffective(options);
        var (_, text, report) = Write(document, effective, cancellationToken);
        return OfficeConversionOutput.Save(report, path, OfficeConversionOutput.Text(text), effective, cancellationToken);
    }

    /// <summary>Writes UTF-8 Markdown to a caller-owned stream and returns the report.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this ChmDocument document, Stream stream, ChmMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ChmMarkdownExportOptions effective = ChmMarkdownExportOptions.CreateEffective(options);
        var (_, text, report) = Write(document, effective, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(text), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes UTF-8 Markdown to a path.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this ChmDocument document, string path,
        ChmMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        ChmMarkdownExportOptions effective = ChmMarkdownExportOptions.CreateEffective(options);
        var (_, text, report) = await Task.Run(() => Write(document, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, OfficeConversionOutput.Text(text), effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes UTF-8 Markdown to a caller-owned stream.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this ChmDocument document, Stream stream,
        ChmMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        ChmMarkdownExportOptions effective = ChmMarkdownExportOptions.CreateEffective(options);
        var (_, text, report) = await Task.Run(() => Write(document, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, OfficeConversionOutput.Text(text), effective, cancellationToken).ConfigureAwait(false);
    }

    internal static ChmConversionResult<string> ConvertToMarkdownWithEvidence(this ChmDocument document, ChmConversionOptions? options = null,
        HtmlMarkdownExportOptions? markdownOptions = null, CancellationToken cancellationToken = default) {
        var (_, text, report) = Convert(document, Combine(options, markdownOptions), cancellationToken);
        return new ChmConversionResult<string>(text, report);
    }

    internal static ChmConversionResult<MarkdownDocument> ConvertToMarkdownDocumentWithEvidence(this ChmDocument document, ChmConversionOptions? options = null,
        HtmlMarkdownExportOptions? markdownOptions = null, CancellationToken cancellationToken = default) {
        var (value, _, report) = Convert(document, Combine(options, markdownOptions), cancellationToken);
        return new ChmConversionResult<MarkdownDocument>(value, report);
    }

    private static ChmMarkdownExportOptions Combine(ChmConversionOptions? options, HtmlMarkdownExportOptions? markdownOptions) {
        var export = new ChmMarkdownExportOptions { ConversionOptions = options ?? new ChmConversionOptions() };
        if (markdownOptions != null) export.MarkdownOptions = markdownOptions;
        export.ConversionOptions.CopyOutputSettingsTo(export);
        return ChmMarkdownExportOptions.CreateEffective(export);
    }

    private static (MarkdownDocument, string, OfficeConversionReport) Write(ChmDocument document, ChmMarkdownExportOptions effective,
        CancellationToken cancellationToken) {
        var (value, text, report) = Convert(document, effective, cancellationToken);
        if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return (value, text, report);
    }

    private static (MarkdownDocument Value, string Text, ChmConversionReport Report) Convert(ChmDocument document,
        ChmMarkdownExportOptions effective, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        ChmConversionOptions configured = effective.ConversionOptions;
        ChmConversionResult<HtmlConversionDocument> projected = document.ToHtmlDocumentResult(configured, cancellationToken);
        HtmlMarkdownExportOptions conversion = effective.MarkdownOptions;
        conversion.MaxInputCharacters = Math.Min(conversion.MaxInputCharacters ?? int.MaxValue, (int)Math.Min(configured.MaxOutputBytes, int.MaxValue));
        var converted = HtmlMarkdownConverterExtensions.ConvertToMarkdownWithEvidence(projected.Value, conversion, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        string markdown = converted.Value.ToMarkdown(conversion.Output, cancellationToken);
        ChmDocument.EnforceOutput(Encoding.UTF8.GetByteCount(markdown), configured);
        cancellationToken.ThrowIfCancellationRequested();
        var report = new ChmConversionReport(projected.Report.TopicPaths,
            projected.Report.Diagnostics.Concat(converted.Report.Diagnostics));
        return (converted.Value, markdown, report);
    }
}
