using OfficeIMO.Core.Internal;
using OfficeIMO.Html;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Html;

public static partial class PowerPointHtmlConverterExtensions {
    /// <summary>Saves a presentation as UTF-8 HTML and returns its completed-stage report.</summary>
    public static OfficeConversionReport SaveAsHtml(this PptCore.PowerPointDocument presentation, string path,
        PowerPointHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        PowerPointHtmlExportOptions effective = PowerPointHtmlExportOptions.CreateEffective(options, path);
        string value = presentation.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.SaveHtml(report, path, OfficeConversionOutput.Text(value), effective.DocumentOutput, effective, cancellationToken);
    }

    /// <summary>Writes a presentation as UTF-8 HTML to a stream, leaves it open and returns its completed-stage report.</summary>
    public static OfficeConversionReport SaveAsHtml(this PptCore.PowerPointDocument presentation, Stream stream,
        PowerPointHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        PowerPointHtmlExportOptions effective = PowerPointHtmlExportOptions.CreateEffective(options);
        string value = presentation.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(value), effective, cancellationToken);
    }

    /// <summary>
    /// Writes a presentation as UTF-8 HTML to <paramref name="stream"/> as a save to <paramref name="destinationPath"/> would: the
    /// external stylesheet is bound to that destination and handed to the current conversion sidecars.
    /// </summary>
    internal static async Task<OfficeConversionReport> SaveAsHtmlForDestinationAsync(PptCore.PowerPointDocument presentation, Stream stream,
        string destinationPath, PowerPointHtmlExportOptions? options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        PowerPointHtmlExportOptions effective = PowerPointHtmlExportOptions.CreateEffective(options, destinationPath);
        using var assets = new OfficeConversionAssets(cancellationToken);
        OfficeConversionResult<string> converted = await presentation.ToHtmlAsync(effective, cancellationToken).ConfigureAwait(false);
        byte[] bytes = OfficeConversionOutput.Text(converted.Value);
        OfficeConversionFailures.Run(converted.Report, () => {
            OfficeHtmlStylesheetFile.Stage(effective.DocumentOutput);
            assets.Check(effective, () => bytes.LongLength);
            assets.Publish(effective.FileConflict);
        });
        OfficeConversionReport report = await OfficeConversionOutput.SaveAsync(converted.Report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
        assets.Accept();
        return report;
    }

    /// <summary>Asynchronously saves a presentation as UTF-8 HTML and returns its completed-stage report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this PptCore.PowerPointDocument presentation, string path,
        PowerPointHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        PowerPointHtmlExportOptions effective = PowerPointHtmlExportOptions.CreateEffective(options, path);
        OfficeConversionResult<string> converted = await presentation.ToHtmlAsync(effective, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveHtmlAsync(converted.Report, path, OfficeConversionOutput.Text(converted.Value),
            effective.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes a presentation as UTF-8 HTML to a stream, leaves it open and returns its completed-stage report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this PptCore.PowerPointDocument presentation, Stream stream,
        PowerPointHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        PowerPointHtmlExportOptions effective = PowerPointHtmlExportOptions.CreateEffective(options);
        OfficeConversionResult<string> converted = await presentation.ToHtmlAsync(effective, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(converted.Report, stream, OfficeConversionOutput.Text(converted.Value), effective,
            cancellationToken).ConfigureAwait(false);
    }
}
