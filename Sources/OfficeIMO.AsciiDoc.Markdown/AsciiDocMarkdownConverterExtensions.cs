using OfficeIMO.Core.Internal;

namespace OfficeIMO.AsciiDoc.Markdown;

/// <summary>Loss-aware conversions between AsciiDoc and Markdown models.</summary>
public static class AsciiDocMarkdownConverterExtensions {
    /// <summary>Converts into a detached Markdown model.</summary>
    public static MarkdownDocument ToMarkdown(this AsciiDocDocument document, AsciiDocMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToMarkdown(options, out report, cancellationToken));

    /// <summary>Converts and retains native diagnostic locations and canonical source evidence.</summary>
    internal static MarkdownDocument ToMarkdown(this AsciiDocDocument document, AsciiDocMarkdownExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        AsciiDocMarkdownExportOptions effective = AsciiDocMarkdownExportOptions.CreateEffective(options);
        var result = AsciiDocToMarkdownConverter.Convert(document, effective, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeConversionOutput.Complete(result.Value, result.Report, effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    /// <summary>Converts asynchronously and returns the model and completed report.</summary>
    public static Task<OfficeConversionResult<MarkdownDocument>> ToMarkdownAsync(this AsciiDocDocument document,
        AsciiDocMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        AsciiDocMarkdownExportOptions effective = AsciiDocMarkdownExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (document.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes converted Markdown and returns the report, including native evidence.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this AsciiDocDocument document,
        string path, AsciiDocMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        AsciiDocMarkdownExportOptions effective = AsciiDocMarkdownExportOptions.CreateEffective(options);
        MarkdownDocument value = document.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output, cancellationToken));
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes converted Markdown and returns the report, including native evidence.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this AsciiDocDocument document,
        Stream stream, AsciiDocMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        AsciiDocMarkdownExportOptions effective = AsciiDocMarkdownExportOptions.CreateEffective(options);
        MarkdownDocument value = document.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output, cancellationToken));
        OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
        return report;
    }

    /// <summary>Asynchronously writes converted Markdown and returns the report, including native evidence.</summary>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this AsciiDocDocument document,
        string path, AsciiDocMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        AsciiDocMarkdownExportOptions effective = AsciiDocMarkdownExportOptions.CreateEffective(options);
        MarkdownDocument value = document.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output, cancellationToken));
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes converted Markdown and returns the report, including native evidence.</summary>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this AsciiDocDocument document,
        Stream stream, AsciiDocMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        AsciiDocMarkdownExportOptions effective = AsciiDocMarkdownExportOptions.CreateEffective(options);
        MarkdownDocument value = document.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output, cancellationToken));
        await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
        return report;
    }

    /// <summary>Converts into a detached AsciiDoc model.</summary>
    public static AsciiDocDocument ToAsciiDoc(this MarkdownDocument document, MarkdownAsciiDocExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToAsciiDoc(options, out report, cancellationToken));

    /// <summary>Converts and retains native diagnostic locations and canonical source evidence.</summary>
    internal static AsciiDocDocument ToAsciiDoc(this MarkdownDocument document, MarkdownAsciiDocExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        MarkdownAsciiDocExportOptions effective = MarkdownAsciiDocExportOptions.CreateEffective(options);
        var result = MarkdownToAsciiDocConverter.Convert(document, effective, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeConversionOutput.Complete(result.Value, result.Report, effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    /// <summary>Converts asynchronously and returns the model and completed report.</summary>
    public static Task<OfficeConversionResult<AsciiDocDocument>> ToAsciiDocAsync(this MarkdownDocument document,
        MarkdownAsciiDocExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkdownAsciiDocExportOptions effective = MarkdownAsciiDocExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (document.ToAsciiDoc(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes converted AsciiDoc and returns the report, including native evidence.</summary>
    public static OfficeConversionReport SaveAsAsciiDoc(this MarkdownDocument document,
        string path, MarkdownAsciiDocExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkdownAsciiDocExportOptions effective = MarkdownAsciiDocExportOptions.CreateEffective(options);
        AsciiDocDocument value = document.ToAsciiDoc(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output));
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes converted AsciiDoc and returns the report, including native evidence.</summary>
    public static OfficeConversionReport SaveAsAsciiDoc(this MarkdownDocument document,
        Stream stream, MarkdownAsciiDocExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkdownAsciiDocExportOptions effective = MarkdownAsciiDocExportOptions.CreateEffective(options);
        AsciiDocDocument value = document.ToAsciiDoc(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output));
        OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
        return report;
    }

    /// <summary>Asynchronously writes converted AsciiDoc and returns the report, including native evidence.</summary>
    public static async Task<OfficeConversionReport> SaveAsAsciiDocAsync(this MarkdownDocument document,
        string path, MarkdownAsciiDocExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkdownAsciiDocExportOptions effective = MarkdownAsciiDocExportOptions.CreateEffective(options);
        AsciiDocDocument value = document.ToAsciiDoc(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output));
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes converted AsciiDoc and returns the report, including native evidence.</summary>
    public static async Task<OfficeConversionReport> SaveAsAsciiDocAsync(this MarkdownDocument document,
        Stream stream, MarkdownAsciiDocExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkdownAsciiDocExportOptions effective = MarkdownAsciiDocExportOptions.CreateEffective(options);
        AsciiDocDocument value = document.ToAsciiDoc(effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output));
        await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
        return report;
    }

    /// <summary>Converts a single block using the attributes and reference catalog in effect at that block.</summary>
    public static MarkdownDocument ToMarkdown(this AsciiDocBlock block, AsciiDocDocumentAttributes attributes,
        AsciiDocMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => block.ToMarkdown(attributes, options, out report, cancellationToken));

    /// <summary>Converts a contextual block while retaining its diagnostics and used footnotes.</summary>
    internal static MarkdownDocument ToMarkdown(this AsciiDocBlock block, AsciiDocDocumentAttributes attributes,
        AsciiDocMarkdownExportOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        AsciiDocMarkdownExportOptions effective = AsciiDocMarkdownExportOptions.CreateEffective(options);
        var result = AsciiDocToMarkdownConverter.ConvertBlock(block, attributes, effective);
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeConversionOutput.Complete(result.Value, result.Report, effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }
}
