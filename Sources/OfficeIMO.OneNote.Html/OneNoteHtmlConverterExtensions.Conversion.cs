using OfficeIMO.Core.Internal;
using OfficeIMO.Html;

namespace OfficeIMO.OneNote.Html;

public static partial class OneNoteHtmlConverterExtensions {
    /// <summary>Converts a section to HTML, as a reading-order document or as drawn pages.</summary>
    public static string ToHtml(this OneNoteSection section, OneNoteHtmlExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => section.ToHtml(options, out report, cancellationToken));

    /// <summary>Converts a section to HTML, as a reading-order document or as drawn pages, and returns the completed conversion report.</summary>
    internal static string ToHtml(this OneNoteSection section, OneNoteHtmlExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(section);
        cancellationToken.ThrowIfCancellationRequested();
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options);
        if (effective.Mode == OneNoteHtmlProjectionMode.VisualPages) {
            string pages = OneNoteVisualHtmlRenderer.Render(section.Name, OneNotePageTraversal.Flatten(section), effective, out OfficeConversionReport rendering);
            return OfficeConversionOutput.CompleteText(pages, rendering, effective, null, out report);
        }
        HtmlTextConversionResult result = section.ConvertToHtmlWithEvidence(effective);
        string value = result.RequireValue();
        OfficeConversionReport source = HtmlConversionEvidence.CreateReport("OneNote", "Html", result.Report.NativeDiagnostics);
        return OfficeConversionOutput.CompleteText(value, source, effective, null, out report);
    }

    /// <summary>Converts a section to HTML, as a reading-order document or as drawn pages, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<string>> ToHtmlAsync(this OneNoteSection section, OneNoteHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (section.ToHtml(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>
    /// Writes a section or a notebook as HTML to <paramref name="stream"/> as a save to <paramref name="destinationPath"/> would, with its
    /// stylesheet handed to the current conversion sidecars.
    /// </summary>
    internal static async Task<OfficeConversionReport> SaveAsHtmlForDestinationAsync(object source, Stream stream, string destinationPath,
        OneNoteHtmlExportOptions? options, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options, destinationPath);
        var (bytes, report) = await Task.Run(() => {
            OfficeConversionReport converted;
            string value = source switch {
                OneNoteSection section => section.ToHtml(effective, out converted, cancellationToken),
                OneNoteNotebook notebook => notebook.ToHtml(effective, out converted, cancellationToken),
                _ => throw new ArgumentException("Pass a OneNote section or notebook.", nameof(source))
            };
            return (OfficeConversionOutput.Text(value), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveHtmlForDestinationAsync(report, stream, bytes, effective.HtmlOptions.DocumentOutput, effective,
            cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this OneNoteSection section, string path, OneNoteHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options, path);
        string value = section.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.SaveHtml(report, path, OfficeConversionOutput.Text(value), effective.HtmlOptions.DocumentOutput, effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this OneNoteSection section, Stream stream, OneNoteHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options);
        string value = section.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(value), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this OneNoteSection section, string path, OneNoteHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options, path);
        var (bytes, report) = await Task.Run(() => {
            string value = section.ToHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveHtmlAsync(report, path, bytes, effective.HtmlOptions.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this OneNoteSection section, Stream stream, OneNoteHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            string value = section.ToHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Converts a notebook to HTML, as a reading-order document or as drawn pages.</summary>
    public static string ToHtml(this OneNoteNotebook notebook, OneNoteHtmlExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => notebook.ToHtml(options, out report, cancellationToken));

    /// <summary>Converts a notebook to HTML, as a reading-order document or as drawn pages, and returns the completed conversion report.</summary>
    internal static string ToHtml(this OneNoteNotebook notebook, OneNoteHtmlExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(notebook);
        cancellationToken.ThrowIfCancellationRequested();
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options);
        if (effective.Mode == OneNoteHtmlProjectionMode.VisualPages) {
            string pages = OneNoteVisualHtmlRenderer.Render(notebook.Name, OneNotePageTraversal.Flatten(notebook), effective, out OfficeConversionReport rendering);
            return OfficeConversionOutput.CompleteText(pages, rendering, effective, null, out report);
        }
        HtmlTextConversionResult result = notebook.ConvertToHtmlWithEvidence(effective);
        string value = result.RequireValue();
        OfficeConversionReport source = HtmlConversionEvidence.CreateReport("OneNote", "Html", result.Report.NativeDiagnostics);
        return OfficeConversionOutput.CompleteText(value, source, effective, null, out report);
    }

    /// <summary>Converts a notebook to HTML, as a reading-order document or as drawn pages, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<string>> ToHtmlAsync(this OneNoteNotebook notebook, OneNoteHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (notebook.ToHtml(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this OneNoteNotebook notebook, string path, OneNoteHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options, path);
        string value = notebook.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.SaveHtml(report, path, OfficeConversionOutput.Text(value), effective.HtmlOptions.DocumentOutput, effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this OneNoteNotebook notebook, Stream stream, OneNoteHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options);
        string value = notebook.ToHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(value), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this OneNoteNotebook notebook, string path, OneNoteHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options, path);
        var (bytes, report) = await Task.Run(() => {
            string value = notebook.ToHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveHtmlAsync(report, path, bytes, effective.HtmlOptions.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this OneNoteNotebook notebook, Stream stream, OneNoteHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            string value = notebook.ToHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

}
