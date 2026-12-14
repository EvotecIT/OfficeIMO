using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Rtf;

namespace OfficeIMO.Html;

public static partial class HtmlRtfConverterExtensions {
    /// <summary>Converts an RTF document to semantic HTML text.</summary>
    public static string ToHtml(this RtfDocument document, RtfHtmlExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToHtml(options, out report, cancellationToken));

    /// <summary>Converts an RTF document to semantic HTML text and returns the completed conversion report.</summary>
    internal static string ToHtml(this RtfDocument document, RtfHtmlExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        RtfHtmlExportOptions effective = RtfHtmlExportOptions.CreateEffective(options);
        RtfToHtmlResult result = document.ConvertToHtmlWithEvidence(effective);
        string value = result.RequireValue();
        OfficeConversionReport source = result.Report;
        return OfficeConversionOutput.CompleteText(value, source, effective, effective.Encoding, out report);
    }

    /// <summary>Converts an RTF document to semantic HTML text, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<string>> ToHtmlAsync(this RtfDocument document, RtfHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        RtfHtmlExportOptions effective = RtfHtmlExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (document.ToHtml(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this RtfDocument document, string path, RtfHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        RtfHtmlExportOptions effective = RtfHtmlExportOptions.CreateEffective(options, path);
        string value = document.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.SaveHtml(report, path, OfficeConversionOutput.Text(value, effective.Encoding), effective.DocumentOutput, effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this RtfDocument document, Stream stream, RtfHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        RtfHtmlExportOptions effective = RtfHtmlExportOptions.CreateEffective(options);
        string value = document.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(value, effective.Encoding), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this RtfDocument document, string path, RtfHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        RtfHtmlExportOptions effective = RtfHtmlExportOptions.CreateEffective(options, path);
        var (bytes, report) = await Task.Run(() => {
            string value = document.ToHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value, effective.Encoding), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveHtmlAsync(report, path, bytes, effective.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes HTML to <paramref name="stream"/> as a save to <paramref name="destinationPath"/> would, with its stylesheet handed to the current conversion sidecars.</summary>
    internal static async Task<OfficeConversionReport> SaveAsHtmlForDestinationAsync(RtfDocument document, Stream stream, string destinationPath,
        RtfHtmlExportOptions? options, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        RtfHtmlExportOptions effective = RtfHtmlExportOptions.CreateEffective(options, destinationPath);
        var (bytes, report) = await Task.Run(() => {
            string value = document.ToHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value, effective.Encoding), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveHtmlForDestinationAsync(report, stream, bytes, effective.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this RtfDocument document, Stream stream, RtfHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        RtfHtmlExportOptions effective = RtfHtmlExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            string value = document.ToHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value, effective.Encoding), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Converts prepared HTML into an RTF document model.</summary>
    public static RtfDocument ToRtf(this HtmlConversionDocument document, HtmlRtfExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToRtf(options, out report, cancellationToken));

    /// <summary>Converts prepared HTML into an RTF document model and returns the completed conversion report.</summary>
    internal static RtfDocument ToRtf(this HtmlConversionDocument document, HtmlRtfExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        HtmlRtfExportOptions effective = HtmlRtfExportOptions.CreateEffective(options);
        HtmlToRtfResult result = document.ConvertToRtfWithEvidence(effective);
        RtfDocument value = result.RequireValue();
        OfficeConversionReport source = result.Report;
        return OfficeConversionOutput.Complete(value, source, effective, out report);
    }

    /// <summary>Converts prepared HTML into an RTF document model, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<RtfDocument>> ToRtfAsync(this HtmlConversionDocument document, HtmlRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        HtmlRtfExportOptions effective = HtmlRtfExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (document.ToRtf(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsRtf(this HtmlConversionDocument document, string path, HtmlRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        HtmlRtfExportOptions effective = HtmlRtfExportOptions.CreateEffective(options);
        using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, path, OfficeConversionOutput.Encode(report, () => value.ToBytes(effective.Output, cancellationToken)), effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsRtf(this HtmlConversionDocument document, Stream stream, HtmlRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        HtmlRtfExportOptions effective = HtmlRtfExportOptions.CreateEffective(options);
        using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Encode(report, () => value.ToBytes(effective.Output, cancellationToken)), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsRtfAsync(this HtmlConversionDocument document, string path, HtmlRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        HtmlRtfExportOptions effective = HtmlRtfExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(effective.Output, cancellationToken)), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsRtfAsync(this HtmlConversionDocument document, Stream stream, HtmlRtfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        HtmlRtfExportOptions effective = HtmlRtfExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using RtfDocument value = document.ToRtf(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Encode(converted, () => value.ToBytes(effective.Output, cancellationToken)), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }
}
