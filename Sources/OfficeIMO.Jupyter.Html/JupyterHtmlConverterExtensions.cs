using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Markdown;
using OfficeIMO.Jupyter.Markdown;

namespace OfficeIMO.Jupyter.Html;

/// <summary>Converts saved notebook cells to offline HTML documents or fragments.</summary>
public static class JupyterHtmlConverterExtensions {
    /// <summary>Converts the notebook to offline HTML.</summary>
    public static string ToHtml(this JupyterDocument notebook, JupyterHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => notebook.ToHtml(options, out report, cancellationToken));

    /// <summary>Converts the notebook to offline HTML and returns its fidelity report.</summary>
    internal static string ToHtml(this JupyterDocument notebook, JupyterHtmlExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(notebook);
        cancellationToken.ThrowIfCancellationRequested();
        return notebook.Render(JupyterHtmlExportOptions.CreateEffective(options), out report, cancellationToken);
    }

    private static string Render(this JupyterDocument notebook, JupyterHtmlExportOptions operation, out OfficeConversionReport report,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(notebook);
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        JupyterHtmlWidgets? widgets = operation.IncludeInteractiveWidgets && operation.ProjectionOptions.IncludeOutputs
            ? new JupyterHtmlWidgets(notebook, cancellationToken)
            : null;
        JupyterHtmlCharts? charts = operation.IncludeInteractiveCharts && operation.ProjectionOptions.IncludeOutputs
            ? new JupyterHtmlCharts(cancellationToken)
            : null;
        if (widgets != null) operation.ProjectionOptions.OutputRenderer = widgets.RenderOutput;
        if (charts != null) operation.ProjectionOptions.ChartRenderer = charts.Render;
        using MarkdownDocument projection = notebook.ToMarkdown(operation.ProjectionOptions, out OfficeConversionReport projectionReport, cancellationToken);
        MarkdownHtmlExportOptions htmlOptions = operation.HtmlOptions;
        htmlOptions.AllowTrustedSvgDataImages = true;
        OfficeHtmlDocumentOptions documentOutput = htmlOptions.DocumentOutput;
        documentOutput.Title ??= operation.ProjectionOptions.Title;
        documentOutput.TitleFallback ??= "Notebook";
        bool fragment = documentOutput.Shell == OfficeHtmlShell.Fragment;
        var mathDiagnostics = new List<OfficeDiagnostic>();
        JupyterHtmlMath.Register(htmlOptions, mathDiagnostics, cancellationToken);
        string html = projection.ToHtml(htmlOptions, out OfficeConversionReport htmlReport);
        if (widgets != null) html = widgets.AddRuntime(html, fragment);
        if (charts != null) html = charts.AddRuntime(html, fragment);
        cancellationToken.ThrowIfCancellationRequested();
        var findings = new OfficeConversionReport("Jupyter", "Html", itemsWritten: projection.Blocks.Count,
            elapsed: timer.Elapsed, diagnostics: projectionReport.Diagnostics.Concat(htmlReport.Diagnostics).Concat(mathDiagnostics)
                .Concat(widgets?.Diagnostics ?? Array.Empty<OfficeDiagnostic>())
                .Concat(charts?.Diagnostics ?? Array.Empty<OfficeDiagnostic>()));
        return OfficeConversionOutput.CompleteText(html, findings, operation, null, out report);
    }

    /// <summary>Converts the notebook to offline HTML and returns its content and report.</summary>
    public static Task<OfficeConversionResult<string>> ToHtmlAsync(this JupyterDocument notebook, JupyterHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        JupyterHtmlExportOptions effective = JupyterHtmlExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() => (notebook.Render(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes UTF-8 HTML to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this JupyterDocument notebook, string path, JupyterHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        JupyterHtmlExportOptions effective = JupyterHtmlExportOptions.CreateEffective(options, path);
        string value = notebook.Render(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.SaveHtml(report, path, OfficeConversionOutput.Text(value), effective.HtmlOptions.DocumentOutput, effective, cancellationToken);
    }

    /// <summary>Writes UTF-8 HTML to a caller-owned stream and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this JupyterDocument notebook, Stream stream, JupyterHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        JupyterHtmlExportOptions effective = JupyterHtmlExportOptions.CreateEffective(options);
        string value = notebook.Render(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(value), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes UTF-8 HTML to a path and returns the conversion report.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this JupyterDocument notebook, string path, JupyterHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        JupyterHtmlExportOptions effective = JupyterHtmlExportOptions.CreateEffective(options, path);
        var (value, report) = await Task.Run(() => (notebook.Render(effective, out OfficeConversionReport converted, cancellationToken), converted), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveHtmlAsync(report, path, OfficeConversionOutput.Text(value), effective.HtmlOptions.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes UTF-8 HTML to <paramref name="stream"/> as a save to <paramref name="destinationPath"/> would, with its stylesheet handed to the current conversion sidecars.</summary>
    internal static async Task<OfficeConversionReport> SaveAsHtmlForDestinationAsync(JupyterDocument notebook, Stream stream, string destinationPath,
        JupyterHtmlExportOptions? options, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        JupyterHtmlExportOptions effective = JupyterHtmlExportOptions.CreateEffective(options, destinationPath);
        var (value, report) = await Task.Run(() => (notebook.Render(effective, out OfficeConversionReport converted, cancellationToken), converted), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveHtmlForDestinationAsync(report, stream, OfficeConversionOutput.Text(value), effective.HtmlOptions.DocumentOutput,
            effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes UTF-8 HTML to a caller-owned stream and returns the conversion report.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this JupyterDocument notebook, Stream stream, JupyterHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        JupyterHtmlExportOptions effective = JupyterHtmlExportOptions.CreateEffective(options);
        var (value, report) = await Task.Run(() => (notebook.Render(effective, out OfficeConversionReport converted, cancellationToken), converted), cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, OfficeConversionOutput.Text(value), effective, cancellationToken).ConfigureAwait(false);
    }
}
