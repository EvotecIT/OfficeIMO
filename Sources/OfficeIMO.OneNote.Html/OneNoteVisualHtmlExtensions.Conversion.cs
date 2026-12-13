using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote.Html;

public static partial class OneNoteVisualHtmlExtensions {
    /// <summary>Converts a section to visual HTML with one SVG canvas per page.</summary>
    public static string ToVisualHtml(this OneNoteSection section, OneNoteVisualHtmlExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => section.ToVisualHtml(options, out report, cancellationToken));

    /// <summary>Converts a section to visual HTML with one SVG canvas per page and returns the completed conversion report.</summary>
    internal static string ToVisualHtml(this OneNoteSection section, OneNoteVisualHtmlExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(section);
        cancellationToken.ThrowIfCancellationRequested();
        OneNoteVisualHtmlExportOptions effective = OneNoteVisualHtmlExportOptions.CreateEffective(options);
        string value = RenderVisual(section.Name, OneNotePageTraversal.Flatten(section), effective, out OfficeConversionReport source);
        return OfficeConversionOutput.CompleteText(value, source, effective, null, out report);
    }

    /// <summary>Converts a section to visual HTML with one SVG canvas per page, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<string>> ToVisualHtmlAsync(this OneNoteSection section, OneNoteVisualHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteVisualHtmlExportOptions effective = OneNoteVisualHtmlExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (section.ToVisualHtml(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsVisualHtml(this OneNoteSection section, string path, OneNoteVisualHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteVisualHtmlExportOptions effective = OneNoteVisualHtmlExportOptions.CreateEffective(options, path);
        string value = section.ToVisualHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.SaveHtml(report, path, OfficeConversionOutput.Text(value), effective.DocumentOutput, effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsVisualHtml(this OneNoteSection section, Stream stream, OneNoteVisualHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteVisualHtmlExportOptions effective = OneNoteVisualHtmlExportOptions.CreateEffective(options);
        string value = section.ToVisualHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(value), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsVisualHtmlAsync(this OneNoteSection section, string path, OneNoteVisualHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteVisualHtmlExportOptions effective = OneNoteVisualHtmlExportOptions.CreateEffective(options, path);
        var (bytes, report) = await Task.Run(() => {
            string value = section.ToVisualHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveHtmlAsync(report, path, bytes, effective.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsVisualHtmlAsync(this OneNoteSection section, Stream stream, OneNoteVisualHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteVisualHtmlExportOptions effective = OneNoteVisualHtmlExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            string value = section.ToVisualHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Converts a notebook to visual HTML with one SVG canvas per page.</summary>
    public static string ToVisualHtml(this OneNoteNotebook notebook, OneNoteVisualHtmlExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => notebook.ToVisualHtml(options, out report, cancellationToken));

    /// <summary>Converts a notebook to visual HTML with one SVG canvas per page and returns the completed conversion report.</summary>
    internal static string ToVisualHtml(this OneNoteNotebook notebook, OneNoteVisualHtmlExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(notebook);
        cancellationToken.ThrowIfCancellationRequested();
        OneNoteVisualHtmlExportOptions effective = OneNoteVisualHtmlExportOptions.CreateEffective(options);
        string value = RenderVisual(notebook.Name, OneNotePageTraversal.Flatten(notebook), effective, out OfficeConversionReport source);
        return OfficeConversionOutput.CompleteText(value, source, effective, null, out report);
    }

    /// <summary>Converts a notebook to visual HTML with one SVG canvas per page, returning the value and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static Task<OfficeConversionResult<string>> ToVisualHtmlAsync(this OneNoteNotebook notebook, OneNoteVisualHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteVisualHtmlExportOptions effective = OneNoteVisualHtmlExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (notebook.ToVisualHtml(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes the converted output to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsVisualHtml(this OneNoteNotebook notebook, string path, OneNoteVisualHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteVisualHtmlExportOptions effective = OneNoteVisualHtmlExportOptions.CreateEffective(options, path);
        string value = notebook.ToVisualHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.SaveHtml(report, path, OfficeConversionOutput.Text(value), effective.DocumentOutput, effective, cancellationToken);
    }

    /// <summary>Writes the converted output to a caller-owned stream, which stays open and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsVisualHtml(this OneNoteNotebook notebook, Stream stream, OneNoteVisualHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteVisualHtmlExportOptions effective = OneNoteVisualHtmlExportOptions.CreateEffective(options);
        string value = notebook.ToVisualHtml(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(value), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes the converted output to a path and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsVisualHtmlAsync(this OneNoteNotebook notebook, string path, OneNoteVisualHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteVisualHtmlExportOptions effective = OneNoteVisualHtmlExportOptions.CreateEffective(options, path);
        var (bytes, report) = await Task.Run(() => {
            string value = notebook.ToVisualHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveHtmlAsync(report, path, bytes, effective.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the converted output to a caller-owned stream and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the output is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsVisualHtmlAsync(this OneNoteNotebook notebook, Stream stream, OneNoteVisualHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        OneNoteVisualHtmlExportOptions effective = OneNoteVisualHtmlExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            string value = notebook.ToVisualHtml(effective, out OfficeConversionReport converted, cancellationToken);
            return (OfficeConversionOutput.Text(value), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

}
