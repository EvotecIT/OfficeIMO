using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Html;

namespace OfficeIMO.Word.Html;

public static partial class WordHtmlConverterExtensions {
    /// <summary>Converts Word to HTML text.</summary>
    public static string ToHtml(this WordDocument document, WordHtmlExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToHtml(options, out report, cancellationToken));
    /// <summary>Converts Word to HTML text and returns completed-stage findings.</summary>
    internal static string ToHtml(this WordDocument document, WordHtmlExportOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        WordHtmlExportOptions effective = WordHtmlExportOptions.CreateEffective(options);
        using var assets = new OfficeConversionAssets(cancellationToken);
        string value = ConvertToHtml(document, effective, assets, out report, cancellationToken);
        OfficeConversionFailures.Run(report, () => assets.Complete(effective.FileConflict));
        return value;
    }

    /// <summary>Converts Word to HTML text with its completed-stage report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<string>> ToHtmlAsync(this WordDocument document, WordHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        WordHtmlExportOptions effective = WordHtmlExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (document.ToHtml(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    private static string ConvertToHtml(WordDocument document, WordHtmlExportOptions effective, OfficeConversionAssets assets,
        out OfficeConversionReport report, CancellationToken cancellationToken) {
        var timer = Stopwatch.StartNew();
        HtmlTextConversionResult result = document.ConvertToHtmlWithEvidence(effective, cancellationToken);
        OfficeConversionReport source = HtmlConversionEvidence.CreateReport("Word", "Html", result.Report.NativeDiagnostics, timer.Elapsed);
        string value = OfficeConversionOutput.CompleteText(result.RequireValue(), source, effective, null, out report);
        OfficeConversionFailures.Run(report, () => assets.Check(effective,
            () => Encoding.UTF8.GetByteCount(value) + OfficeHtmlStylesheetFile.ByteCount(effective.DocumentOutput)));
        return value;
    }

    /// <summary>Converts prepared HTML into a Word document.</summary>
    public static WordDocument ToWord(this HtmlConversionDocument document, HtmlWordExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToWord(options, out report, cancellationToken));
    /// <summary>Converts prepared HTML into Word and returns completed-stage findings.</summary>
    internal static WordDocument ToWord(this HtmlConversionDocument document, HtmlWordExportOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        var result = document.ConvertToWordWithEvidence(options, cancellationToken);
        report = HtmlConversionEvidence.CreateReport("Html", "Word", result.Report.NativeDiagnostics, timer.Elapsed);
        return CompleteWord(result, report, options);
    }
    /// <summary>Converts prepared HTML into Word with its completed-stage report.</summary>
    public static async Task<OfficeConversionResult<WordDocument>> ToWordAsync(this HtmlConversionDocument document, HtmlWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = options?.Clone();
        var timer = Stopwatch.StartNew();
        var result = await document.ConvertToWordWithEvidenceAsync(options, cancellationToken).ConfigureAwait(false);
        var report = HtmlConversionEvidence.CreateReport("Html", "Word", result.Report.NativeDiagnostics, timer.Elapsed);
        return new OfficeConversionResult<WordDocument>(CompleteWord(result, report, options), report);
    }

    private static WordDocument CompleteWord(HtmlToWordResult result, OfficeConversionReport report, HtmlWordExportOptions? options) {
        try {
            if (options?.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return result.RequireValue();
        } catch {
            result.Value.Dispose();
            throw;
        }
    }

    /// <summary>Saves converted HTML content with its completed-stage report.</summary>
    public static OfficeConversionReport SaveAsHtml(this WordDocument document, string path, WordHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        WordHtmlExportOptions effective = WordHtmlExportOptions.CreateEffective(options, path);
        using var assets = new OfficeConversionAssets(cancellationToken);
        string value = ConvertToHtml(document, effective, assets, out OfficeConversionReport report, cancellationToken);
        OfficeConversionFailures.Run(report, () => assets.Publish(effective.FileConflict));
        report = OfficeConversionOutput.SaveHtml(report, path, OfficeConversionOutput.Text(value), effective.DocumentOutput, effective, cancellationToken);
        assets.Accept();
        return report;
    }

    /// <summary>Saves converted HTML content with its completed-stage report.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this WordDocument document, string path, WordHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        WordHtmlExportOptions effective = WordHtmlExportOptions.CreateEffective(options, path);
        using var assets = new OfficeConversionAssets(cancellationToken);
        var (bytes, report) = await EncodeHtmlAsync(document, effective, assets, cancellationToken).ConfigureAwait(false);
        OfficeConversionFailures.Run(report, () => assets.Publish(effective.FileConflict));
        report = await OfficeConversionOutput.SaveHtmlAsync(report, path, bytes, effective.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
        assets.Accept();
        return report;
    }

    /// <summary>Saves converted HTML content with its completed-stage report.</summary>
    public static OfficeConversionReport SaveAsHtml(this WordDocument document, Stream stream, WordHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(stream);
        WordHtmlExportOptions effective = WordHtmlExportOptions.CreateEffective(options);
        using var assets = new OfficeConversionAssets(cancellationToken);
        string value = ConvertToHtml(document, effective, assets, out OfficeConversionReport report, cancellationToken);
        OfficeConversionFailures.Run(report, () => assets.Publish(effective.FileConflict));
        report = OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(value), effective, cancellationToken);
        assets.Accept();
        return report;
    }

    /// <summary>Saves converted HTML content with its completed-stage report.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this WordDocument document, Stream stream, WordHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(stream);
        WordHtmlExportOptions effective = WordHtmlExportOptions.CreateEffective(options);
        using var assets = new OfficeConversionAssets(cancellationToken);
        var (bytes, report) = await EncodeHtmlAsync(document, effective, assets, cancellationToken).ConfigureAwait(false);
        OfficeConversionFailures.Run(report, () => assets.Publish(effective.FileConflict));
        report = await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
        assets.Accept();
        return report;
    }

    /// <summary>
    /// Writes HTML to <paramref name="stream"/> as a save to <paramref name="destinationPath"/> would: image files, their links
    /// and the external stylesheet are bound to that destination and handed to the current conversion sidecars.
    /// </summary>
    internal static async Task<OfficeConversionReport> SaveAsHtmlForDestinationAsync(WordDocument document, Stream stream, string destinationPath,
        WordHtmlExportOptions? options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        WordHtmlExportOptions effective = WordHtmlExportOptions.CreateEffective(options, destinationPath);
        using var assets = new OfficeConversionAssets(cancellationToken);
        var (bytes, report) = await EncodeHtmlAsync(document, effective, assets, cancellationToken).ConfigureAwait(false);
        OfficeConversionFailures.Run(report, () => {
            OfficeHtmlStylesheetFile.Stage(effective.DocumentOutput);
            assets.Check(effective, () => bytes.LongLength);
            assets.Publish(effective.FileConflict);
        });
        report = await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
        assets.Accept();
        return report;
    }

    private static Task<(byte[] Bytes, OfficeConversionReport Report)> EncodeHtmlAsync(WordDocument document, WordHtmlExportOptions effective,
        OfficeConversionAssets assets, CancellationToken cancellationToken) => Task.Run(() => {
            string value = ConvertToHtml(document, effective, assets, out OfficeConversionReport report, cancellationToken);
            return (OfficeConversionOutput.Text(value), report);
        }, cancellationToken);

    /// <summary>Saves converted Word content with its completed-stage report.</summary>
    public static OfficeConversionReport SaveAsWord(this HtmlConversionDocument document, string path, HtmlWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        WordDocument.RequireDestination(path);
        HtmlWordExportOptions effective = options?.Clone() ?? new HtmlWordExportOptions();
        using WordDocument value = document.ToWord(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode<WordSaveOptions>(ref report, effective, save => value.EncodeForPath(path, save));
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Saves converted Word content with its completed-stage report.</summary>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this HtmlConversionDocument document, string path, HtmlWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        WordDocument.RequireDestination(path);
        HtmlWordExportOptions effective = options?.Clone() ?? new HtmlWordExportOptions();
        OfficeConversionResult<WordDocument> converted = await document.ToWordAsync(effective, cancellationToken).ConfigureAwait(false);
        using WordDocument value = converted.Value;
        OfficeConversionReport report = converted.Report;
        byte[] bytes = OfficeConversionOutput.Encode<WordSaveOptions>(ref report, effective, save => value.EncodeForPath(path, save));
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Saves converted Word content with its completed-stage report.</summary>
    public static OfficeConversionReport SaveAsWord(this HtmlConversionDocument document, Stream stream, HtmlWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        HtmlWordExportOptions effective = options?.Clone() ?? new HtmlWordExportOptions();
        using WordDocument value = document.ToWord(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode<WordSaveOptions>(ref report, effective, save => value.ToBytes(save));
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Saves converted Word content with its completed-stage report.</summary>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this HtmlConversionDocument document, Stream stream, HtmlWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        HtmlWordExportOptions effective = options?.Clone() ?? new HtmlWordExportOptions();
        OfficeConversionResult<WordDocument> converted = await document.ToWordAsync(effective, cancellationToken).ConfigureAwait(false);
        using WordDocument value = converted.Value;
        OfficeConversionReport report = converted.Report;
        byte[] bytes = OfficeConversionOutput.Encode<WordSaveOptions>(ref report, effective, save => value.ToBytes(save));
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }
}
