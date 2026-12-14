using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Markdown;

namespace OfficeIMO.Word.Markdown;

public static partial class WordMarkdownConverterExtensions {
    internal static OfficeConversionReport CreateReport(WordMarkdownConversionReport evidence, string source, string target, TimeSpan elapsed, string? path = null) =>
        new OfficeConversionReport(source, target, path, elapsed: elapsed,
            diagnostics: evidence.NativeDiagnostics.Select(d => new OfficeDiagnostic(d.Code, d.Severity, d.Message, d.Location,
                format: d.Format ?? source, lossKind: d.LossKind)));

    /// <summary>Converts Word to a Markdown document.</summary>
    public static MarkdownDocument ToMarkdown(this WordDocument document, WordMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToMarkdown(options, out report, cancellationToken));

    /// <summary>Converts Word to Markdown and returns completed-stage findings.</summary>
    internal static MarkdownDocument ToMarkdown(this WordDocument document, WordMarkdownExportOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        return ConvertToMarkdown(document, WordMarkdownExportOptions.CreateEffective(options), out report, cancellationToken);
    }

    /// <summary>Converts Word to Markdown with its completed-stage report.</summary>
    public static Task<OfficeConversionResult<MarkdownDocument>> ToMarkdownAsync(this WordDocument document, WordMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        WordMarkdownExportOptions effective = WordMarkdownExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => {
            MarkdownDocument value = ConvertToMarkdown(document, effective, out OfficeConversionReport report, cancellationToken);
            return (value, report);
        }, cancellationToken);
    }

    /// <summary>Saves converted Markdown content with a completed-stage report.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this WordDocument document, string path, WordMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var assets = new OfficeConversionAssets(cancellationToken);
        WordMarkdownExportOptions effective = CreateFileSaveOptions(path, options);
        byte[] bytes = EncodeMarkdown(document, effective, assets, out OfficeConversionReport report, cancellationToken);
        OfficeConversionFailures.Run(report, () => assets.Publish(effective.FileConflict));
        report = OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
        assets.Accept();
        return report;
    }

    /// <summary>Saves converted Markdown content with a completed-stage report.</summary>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this WordDocument document, string path, WordMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var assets = new OfficeConversionAssets(cancellationToken);
        WordMarkdownExportOptions effective = CreateFileSaveOptions(path, options);
        byte[] bytes = EncodeMarkdown(document, effective, assets, out OfficeConversionReport report, cancellationToken);
        OfficeConversionFailures.Run(report, () => assets.Publish(effective.FileConflict));
        report = await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
        assets.Accept();
        return report;
    }

    /// <summary>Saves converted Markdown content with a completed-stage report.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this WordDocument document, Stream stream, WordMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(stream);
        using var assets = new OfficeConversionAssets(cancellationToken);
        WordMarkdownExportOptions effective = WordMarkdownExportOptions.CreateEffective(options);
        byte[] bytes = EncodeMarkdown(document, effective, assets, out OfficeConversionReport report, cancellationToken);
        OfficeConversionFailures.Run(report, () => assets.Publish(effective.FileConflict));
        report = OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
        assets.Accept();
        return report;
    }

    /// <summary>Saves converted Markdown content with a completed-stage report.</summary>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this WordDocument document, Stream stream, WordMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(stream);
        using var assets = new OfficeConversionAssets(cancellationToken);
        WordMarkdownExportOptions effective = WordMarkdownExportOptions.CreateEffective(options);
        byte[] bytes = EncodeMarkdown(document, effective, assets, out OfficeConversionReport report, cancellationToken);
        OfficeConversionFailures.Run(report, () => assets.Publish(effective.FileConflict));
        report = await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
        assets.Accept();
        return report;
    }

    /// <summary>
    /// Writes Markdown to <paramref name="stream"/> as a save to <paramref name="destinationPath"/> would: image and visual fallback
    /// files and their links are bound to that destination and handed to the current conversion sidecars.
    /// </summary>
    internal static async Task<OfficeConversionReport> SaveAsMarkdownForDestinationAsync(WordDocument document, Stream stream, string destinationPath,
        WordMarkdownExportOptions? options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        using var assets = new OfficeConversionAssets(cancellationToken);
        WordMarkdownExportOptions effective = CreateFileSaveOptions(destinationPath, options);
        byte[] bytes = EncodeMarkdown(document, effective, assets, out OfficeConversionReport report, cancellationToken);
        OfficeConversionFailures.Run(report, () => assets.Publish(effective.FileConflict));
        report = await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
        assets.Accept();
        return report;
    }

    /// <summary>Converts Markdown to a Word document.</summary>
    public static WordDocument ToWord(this MarkdownDocument document, MarkdownWordExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToWord(options, out report, cancellationToken));

    /// <summary>Converts Markdown to Word and returns completed-stage findings.</summary>
    internal static WordDocument ToWord(this MarkdownDocument document, MarkdownWordExportOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        MarkdownWordExportOptions effective = MarkdownWordExportOptions.CreateEffective(options);
        MarkdownWordRemoteImages.PrepareAsync(document, effective, cancellationToken).GetAwaiter().GetResult();
        return ConvertToWord(document, effective, out report, cancellationToken);
    }

    /// <summary>Converts Markdown to Word with its completed-stage report.</summary>
    public static Task<OfficeConversionResult<WordDocument>> ToWordAsync(this MarkdownDocument document, MarkdownWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        return ConvertToWordAsync(document, MarkdownWordExportOptions.CreateEffective(options), cancellationToken);
    }

    /// <summary>Saves converted Word content with a completed-stage report.</summary>
    public static OfficeConversionReport SaveAsWord(this MarkdownDocument document, string path, MarkdownWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        WordDocument.RequireDestination(path);
        MarkdownWordExportOptions effective = MarkdownWordExportOptions.CreateEffective(options);
        using WordDocument value = document.ToWord(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode<WordSaveOptions>(ref report, effective, save => value.EncodeForPath(path, save));
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Saves converted Word content with a completed-stage report.</summary>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this MarkdownDocument document, string path, MarkdownWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        WordDocument.RequireDestination(path);
        MarkdownWordExportOptions effective = MarkdownWordExportOptions.CreateEffective(options);
        OfficeConversionResult<WordDocument> converted = await ConvertToWordAsync(document, effective, cancellationToken).ConfigureAwait(false);
        using WordDocument value = converted.Value;
        OfficeConversionReport report = converted.Report;
        byte[] bytes = OfficeConversionOutput.Encode<WordSaveOptions>(ref report, effective, save => value.EncodeForPath(path, save));
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Saves converted Word content with a completed-stage report.</summary>
    public static OfficeConversionReport SaveAsWord(this MarkdownDocument document, Stream stream, MarkdownWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        MarkdownWordExportOptions effective = MarkdownWordExportOptions.CreateEffective(options);
        using WordDocument value = document.ToWord(effective, out OfficeConversionReport report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode<WordSaveOptions>(ref report, effective, save => value.ToBytes(save));
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Saves converted Word content with a completed-stage report.</summary>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this MarkdownDocument document, Stream stream, MarkdownWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(stream);
        MarkdownWordExportOptions effective = MarkdownWordExportOptions.CreateEffective(options);
        OfficeConversionResult<WordDocument> converted = await ConvertToWordAsync(document, effective, cancellationToken).ConfigureAwait(false);
        using WordDocument value = converted.Value;
        OfficeConversionReport report = converted.Report;
        byte[] bytes = OfficeConversionOutput.Encode<WordSaveOptions>(ref report, effective, save => value.ToBytes(save));
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Adds converted Markdown to an open document: at the bookmark or content control the options name, otherwise at its
    /// template insertion point or the end.
    /// </summary>
    /// <remarks>
    /// The content is in the document when <see cref="OfficeLossPolicy.Fail"/> reports a loss, so discard the document then.
    /// <see cref="MarkdownWordExportOptions.TemplatePath"/> must stay null.
    /// </remarks>
    /// <returns>The conversion report.</returns>
    public static OfficeConversionReport AddMarkdown(this WordDocument document, MarkdownDocument markdown, MarkdownWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkdownWordExportOptions effective = CreateInsertionOptions(document, markdown, options);
        MarkdownWordRemoteImages.PrepareAsync(markdown, effective, cancellationToken).GetAwaiter().GetResult();
        return AddConvertedMarkdown(document, markdown, effective, cancellationToken);
    }

    /// <inheritdoc cref="AddMarkdown(WordDocument, MarkdownDocument, MarkdownWordExportOptions?, CancellationToken)"/>
    public static async Task<OfficeConversionReport> AddMarkdownAsync(this WordDocument document, MarkdownDocument markdown, MarkdownWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkdownWordExportOptions effective = CreateInsertionOptions(document, markdown, options);
        await MarkdownWordRemoteImages.PrepareAsync(markdown, effective, cancellationToken).ConfigureAwait(false);
        return await Task.Run(() => AddConvertedMarkdown(document, markdown, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
    }

    private static MarkdownWordExportOptions CreateInsertionOptions(WordDocument document, MarkdownDocument markdown, MarkdownWordExportOptions? options) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(markdown);
        MarkdownWordExportOptions effective = MarkdownWordExportOptions.CreateEffective(options);
        if (effective.TemplatePath != null)
            throw new ArgumentException("AddMarkdown writes into the open document, so TemplatePath must stay null.", nameof(options));
        return effective;
    }

    private static OfficeConversionReport AddConvertedMarkdown(WordDocument document, MarkdownDocument markdown, MarkdownWordExportOptions effective, CancellationToken cancellationToken) {
        var timer = Stopwatch.StartNew();
        MarkdownToWordResult result = ConvertToWordResult(markdown, effective, document, cancellationToken);
        OfficeConversionReport report = CreateReport(result.Report, "Markdown", "Word", timer.Elapsed);
        if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return report;
    }

    private static MarkdownDocument ConvertToMarkdown(WordDocument document, WordMarkdownExportOptions effective, out OfficeConversionReport report, CancellationToken cancellationToken) {
        using var assets = new OfficeConversionAssets(cancellationToken);
        var timer = Stopwatch.StartNew();
        WordToMarkdownResult result = ConvertToMarkdownResult(document, effective, cancellationToken);
        try {
            cancellationToken.ThrowIfCancellationRequested();
            report = CreateReport(result.Report, "Word", "Markdown", timer.Elapsed);
            if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            OfficeConversionFailures.Run(report, () => {
                assets.Check(effective, () => 0);
                assets.Complete(effective.FileConflict);
            });
            return result.RequireValue();
        } catch { result.Value.Dispose(); throw; }
    }

    private static byte[] EncodeMarkdown(WordDocument document, WordMarkdownExportOptions effective, OfficeConversionAssets assets, out OfficeConversionReport report, CancellationToken cancellationToken) {
        using MarkdownDocument value = ConvertToMarkdown(document, effective, out report, cancellationToken);
        byte[] bytes = OfficeConversionOutput.Encode(ref report, () => value.ToBytesWithReport(effective.Output, cancellationToken));
        OfficeConversionFailures.Run(report, () => assets.Check(effective, () => bytes.LongLength));
        return bytes;
    }

    private static WordDocument ConvertToWord(MarkdownDocument document, MarkdownWordExportOptions effective, out OfficeConversionReport report, CancellationToken cancellationToken) {
        var timer = Stopwatch.StartNew();
        MarkdownToWordResult result = ConvertToWordResult(document, effective, target: null, cancellationToken);
        return OfficeConversionOutput.Complete(result.RequireValue(), CreateReport(result.Report, "Markdown", "Word", timer.Elapsed),
            effective.LossPolicy == OfficeLossPolicy.Fail, out report);
    }

    private static async Task<OfficeConversionResult<WordDocument>> ConvertToWordAsync(MarkdownDocument document, MarkdownWordExportOptions effective, CancellationToken cancellationToken) {
        await MarkdownWordRemoteImages.PrepareAsync(document, effective, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.RunAsync(() => {
            WordDocument value = ConvertToWord(document, effective, out OfficeConversionReport report, cancellationToken);
            return (value, report);
        }, cancellationToken).ConfigureAwait(false);
    }
}
