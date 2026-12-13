using OfficeIMO.Core.Internal;

namespace OfficeIMO.Latex.Markdown;

/// <summary>Loss-aware conversions between Latex and Markdown models.</summary>
public static class LatexMarkdownConverterExtensions {
    /// <summary>Converts into a detached Markdown model.</summary>
    public static MarkdownDocument ToMarkdown(this LatexDocument document, LatexMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToMarkdown(options, out report, cancellationToken));

    /// <summary>Converts and retains native diagnostic locations and canonical source evidence.</summary>
    internal static MarkdownDocument ToMarkdown(this LatexDocument document, LatexMarkdownExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        LatexMarkdownExportOptions effective = LatexMarkdownExportOptions.CreateEffective(options);
        var result = LatexToMarkdownConverter.Project(document, effective, cancellationToken).Result;
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeConversionOutput.Complete(result.Value, result.Report, effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    /// <summary>Converts asynchronously and returns the model and completed report.</summary>
    public static Task<OfficeConversionResult<MarkdownDocument>> ToMarkdownAsync(this LatexDocument document,
        LatexMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        LatexMarkdownExportOptions effective = LatexMarkdownExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (document.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes converted Markdown and returns the report, including native evidence.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this LatexDocument document,
        string path, LatexMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        LatexMarkdownExportOptions effective = LatexMarkdownExportOptions.CreateEffective(options);
        MarkdownDocument value = document.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output, cancellationToken));
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes converted Markdown and returns the report, including native evidence.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this LatexDocument document,
        Stream stream, LatexMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        LatexMarkdownExportOptions effective = LatexMarkdownExportOptions.CreateEffective(options);
        MarkdownDocument value = document.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output, cancellationToken));
        OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
        return report;
    }

    /// <summary>Asynchronously writes converted Markdown and returns the report, including native evidence.</summary>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this LatexDocument document,
        string path, LatexMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        LatexMarkdownExportOptions effective = LatexMarkdownExportOptions.CreateEffective(options);
        MarkdownDocument value = document.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output, cancellationToken));
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes converted Markdown and returns the report, including native evidence.</summary>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this LatexDocument document,
        Stream stream, LatexMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        LatexMarkdownExportOptions effective = LatexMarkdownExportOptions.CreateEffective(options);
        MarkdownDocument value = document.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output, cancellationToken));
        await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
        return report;
    }

    /// <summary>Converts into a detached Latex model.</summary>
    public static LatexDocument ToLatex(this MarkdownDocument document, MarkdownLatexExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToLatex(options, out report, cancellationToken));

    /// <summary>Converts and retains native diagnostic locations and canonical source evidence.</summary>
    internal static LatexDocument ToLatex(this MarkdownDocument document, MarkdownLatexExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        MarkdownLatexExportOptions effective = MarkdownLatexExportOptions.CreateEffective(options);
        var result = MarkdownToLatexConverter.Convert(document, effective, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeConversionOutput.Complete(result.Value, result.Report, effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    /// <summary>Converts asynchronously and returns the model and completed report.</summary>
    public static Task<OfficeConversionResult<LatexDocument>> ToLatexAsync(this MarkdownDocument document,
        MarkdownLatexExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkdownLatexExportOptions effective = MarkdownLatexExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (document.ToLatex(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes converted Latex and returns the report, including native evidence.</summary>
    public static OfficeConversionReport SaveAsLatex(this MarkdownDocument document,
        string path, MarkdownLatexExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkdownLatexExportOptions effective = MarkdownLatexExportOptions.CreateEffective(options);
        LatexDocument value = document.ToLatex(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output));
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes converted Latex and returns the report, including native evidence.</summary>
    public static OfficeConversionReport SaveAsLatex(this MarkdownDocument document,
        Stream stream, MarkdownLatexExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkdownLatexExportOptions effective = MarkdownLatexExportOptions.CreateEffective(options);
        LatexDocument value = document.ToLatex(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output));
        OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
        return report;
    }

    /// <summary>Asynchronously writes converted Latex and returns the report, including native evidence.</summary>
    public static async Task<OfficeConversionReport> SaveAsLatexAsync(this MarkdownDocument document,
        string path, MarkdownLatexExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkdownLatexExportOptions effective = MarkdownLatexExportOptions.CreateEffective(options);
        LatexDocument value = document.ToLatex(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output));
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes converted Latex and returns the report, including native evidence.</summary>
    public static async Task<OfficeConversionReport> SaveAsLatexAsync(this MarkdownDocument document,
        Stream stream, MarkdownLatexExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkdownLatexExportOptions effective = MarkdownLatexExportOptions.CreateEffective(options);
        LatexDocument value = document.ToLatex(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output));
        await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
        return report;
    }

}
