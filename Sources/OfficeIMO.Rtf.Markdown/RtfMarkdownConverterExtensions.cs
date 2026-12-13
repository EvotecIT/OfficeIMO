using System.Text;
using OfficeIMO.Markdown;
using OfficeIMO.Rtf;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Rtf.Markdown;

/// <summary>Semantic conversion between OfficeIMO RTF and Markdown document models.</summary>
public static partial class RtfMarkdownConverterExtensions {
    internal static RtfConversionResult<MarkdownDocument> ConvertToMarkdownWithEvidence(this RtfDocument document, RtfMarkdownExportOptions? options = null) {
        ArgumentNullException.ThrowIfNull(document);
        var context = new RtfToMarkdownConversionContext(options ?? new RtfMarkdownExportOptions());
        context.ConversionReport.Merge(document.GetStyleConversionDiagnostics());
        MarkdownDocument value = RtfToMarkdownConverter.Convert(document, context);
        return new RtfConversionResult<MarkdownDocument>(value, context.ConversionReport);
    }

    internal static RtfConversionResult<string> ConvertToMarkdownTextWithEvidence(this RtfDocument document, RtfMarkdownExportOptions? options = null) {
        RtfConversionResult<MarkdownDocument> converted = document.ConvertToMarkdownWithEvidence(options);
        return new RtfConversionResult<string>(converted.Value.ToMarkdown(options?.Output), converted.Report);
    }

    internal static RtfConversionResult<RtfDocument> ConvertToRtfWithEvidence(this MarkdownDocument markdown, MarkdownRtfExportOptions? options = null) {
        ArgumentNullException.ThrowIfNull(markdown);
        var context = new MarkdownToRtfConversionContext(options ?? new MarkdownRtfExportOptions());
        RtfDocument value = MarkdownToRtfConverter.Convert(markdown, context);
        return new RtfConversionResult<RtfDocument>(value, context.ConversionReport);
    }

    /// <summary>Converts an RTF document into a Markdown document model.</summary>
    public static MarkdownDocument ToMarkdown(this RtfDocument document, RtfMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToMarkdown(options, out report, cancellationToken));

    /// <summary>Converts an RTF document into a Markdown document model and returns the completed conversion report.</summary>
    internal static MarkdownDocument ToMarkdown(this RtfDocument document, RtfMarkdownExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        RtfMarkdownExportOptions effective = RtfMarkdownExportOptions.CreateEffective(options);
        RtfConversionResult<MarkdownDocument> result = document.ConvertToMarkdownWithEvidence(effective);
        MarkdownDocument value = result.Value;
        OfficeConversionReport source = result.Report;
        return OfficeConversionOutput.Complete(value, source, effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    /// <summary>Converts an RTF document into a Markdown document model, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<MarkdownDocument>> ToMarkdownAsync(this RtfDocument document, RtfMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        RtfMarkdownExportOptions effective = RtfMarkdownExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (document.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this RtfDocument document, string path, RtfMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        RtfMarkdownExportOptions effective = RtfMarkdownExportOptions.CreateEffective(options);
        MarkdownDocument value = document.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output, cancellationToken));
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this RtfDocument document, Stream stream, RtfMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        RtfMarkdownExportOptions effective = RtfMarkdownExportOptions.CreateEffective(options);
        MarkdownDocument value = document.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output, cancellationToken));
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this RtfDocument document, string path, RtfMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        RtfMarkdownExportOptions effective = RtfMarkdownExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            MarkdownDocument value = document.ToMarkdown(effective, out OfficeConversionReport converted, cancellationToken);
            byte[] encoded = OfficeConversionOutput.Encode(ref converted, () => value.ToBytesWithReport(effective.Output, cancellationToken));
            return (encoded, converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this RtfDocument document, Stream stream, RtfMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        RtfMarkdownExportOptions effective = RtfMarkdownExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            MarkdownDocument value = document.ToMarkdown(effective, out OfficeConversionReport converted, cancellationToken);
            byte[] encoded = OfficeConversionOutput.Encode(ref converted, () => value.ToBytesWithReport(effective.Output, cancellationToken));
            return (encoded, converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Converts a Markdown document into an RTF document model.</summary>
    public static RtfDocument ToRtf(this MarkdownDocument markdown, MarkdownRtfExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => markdown.ToRtf(options, out report, cancellationToken));

    /// <summary>Converts a Markdown document into an RTF document model and returns the completed conversion report.</summary>
    internal static RtfDocument ToRtf(this MarkdownDocument markdown, MarkdownRtfExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(markdown);
        cancellationToken.ThrowIfCancellationRequested();
        MarkdownRtfExportOptions effective = MarkdownRtfExportOptions.CreateEffective(options);
        RtfConversionResult<RtfDocument> result = markdown.ConvertToRtfWithEvidence(effective);
        RtfDocument value = result.Value;
        OfficeConversionReport source = result.Report;
        return OfficeConversionOutput.Complete(value, source, effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    /// <summary>Converts a Markdown document into an RTF document model, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<RtfDocument>> ToRtfAsync(this MarkdownDocument markdown, MarkdownRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        MarkdownRtfExportOptions effective = MarkdownRtfExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (markdown.ToRtf(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsRtf(this MarkdownDocument markdown, string path, MarkdownRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        MarkdownRtfExportOptions effective = MarkdownRtfExportOptions.CreateEffective(options);
        using RtfDocument value = markdown.ToRtf(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, path, OfficeConversionOutput.Encode(report, () => value.ToBytes(effective.Output, cancellationToken)), effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsRtf(this MarkdownDocument markdown, Stream stream, MarkdownRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        MarkdownRtfExportOptions effective = MarkdownRtfExportOptions.CreateEffective(options);
        using RtfDocument value = markdown.ToRtf(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Encode(report, () => value.ToBytes(effective.Output, cancellationToken)), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsRtfAsync(this MarkdownDocument markdown, string path, MarkdownRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        MarkdownRtfExportOptions effective = MarkdownRtfExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using RtfDocument value = markdown.ToRtf(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(effective.Output, cancellationToken)), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsRtfAsync(this MarkdownDocument markdown, Stream stream, MarkdownRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        MarkdownRtfExportOptions effective = MarkdownRtfExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using RtfDocument value = markdown.ToRtf(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(effective.Output, cancellationToken)), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }
}
