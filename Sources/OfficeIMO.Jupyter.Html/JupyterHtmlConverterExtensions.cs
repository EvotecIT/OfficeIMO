using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Markdown;
using OfficeIMO.Jupyter.Markdown;

namespace OfficeIMO.Jupyter.Html;

/// <summary>Converts saved notebook cells to offline HTML documents or fragments.</summary>
public static class JupyterHtmlConverterExtensions {
    /// <summary>Converts the notebook to offline HTML.</summary>
    public static string ToHtml(this JupyterDocument notebook, JupyterHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) => notebook.ToHtml(options, out _, cancellationToken);

    /// <summary>Converts the notebook to offline HTML and returns its fidelity report.</summary>
    public static string ToHtml(this JupyterDocument notebook, JupyterHtmlExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(notebook);
        cancellationToken.ThrowIfCancellationRequested();
        JupyterHtmlExportOptions operation = (options ?? new JupyterHtmlExportOptions()).Clone();
        operation.ProjectionOptions.Validate();
        bool failOnLoss = operation.FailOnLoss || operation.ProjectionOptions.LossPolicy == OfficeLossPolicy.Fail;
        operation.ProjectionOptions.LossPolicy = OfficeLossPolicy.Report;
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
        var htmlOptions = new MarkdownHtmlExportOptions {
            Kind = operation.Fragment ? MarkdownHtmlKind.Fragment : MarkdownHtmlKind.Document,
            Title = operation.ProjectionOptions.Title ?? "Notebook",
            Style = operation.Style,
            AssetMode = MarkdownAssetMode.Offline,
            RawHtmlHandling = MarkdownRawHtmlHandling.Escape,
            BlockExternalHttpImages = true,
            AllowTrustedSvgDataImages = true
        };
        var mathDiagnostics = new List<OfficeDiagnostic>();
        JupyterHtmlMath.Register(htmlOptions, mathDiagnostics, cancellationToken);
        string html = projection.ToHtml(htmlOptions, out OfficeConversionReport htmlReport);
        if (widgets != null) html = widgets.AddRuntime(html, operation.Fragment);
        if (charts != null) html = charts.AddRuntime(html, operation.Fragment);
        cancellationToken.ThrowIfCancellationRequested();
        var findings = new OfficeConversionReport("Jupyter", "Html", itemsWritten: projection.Blocks.Count,
            elapsed: timer.Elapsed, diagnostics: projectionReport.Diagnostics.Concat(htmlReport.Diagnostics).Concat(mathDiagnostics)
                .Concat(widgets?.Diagnostics ?? Array.Empty<OfficeDiagnostic>())
                .Concat(charts?.Diagnostics ?? Array.Empty<OfficeDiagnostic>()));
        return OfficeConversionOutput.Complete(html, findings, failOnLoss, out report);
    }

    /// <summary>Converts the notebook to offline HTML and returns its content and report.</summary>
    public static Task<OfficeConversionResult<string>> ToHtmlAsync(this JupyterDocument notebook, JupyterHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        options = options?.Clone();
        return OfficeConversionOutput.RunAsync(() => (notebook.ToHtml(options, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes UTF-8 HTML to a path and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this JupyterDocument notebook, string path, JupyterHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string value = notebook.ToHtml(options, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, path, OfficeConversionOutput.Text(value));
    }

    /// <summary>Writes UTF-8 HTML to a caller-owned stream and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this JupyterDocument notebook, Stream stream, JupyterHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        string value = notebook.ToHtml(options, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(value));
    }

    /// <summary>Asynchronously writes UTF-8 HTML to a path and returns the conversion report.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this JupyterDocument notebook, string path, JupyterHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        OfficeConversionResult<string> converted = await notebook.ToHtmlAsync(options, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(converted.Report, path, OfficeConversionOutput.Text(converted.Value), cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes UTF-8 HTML to a caller-owned stream and returns the conversion report.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this JupyterDocument notebook, Stream stream, JupyterHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        OfficeConversionResult<string> converted = await notebook.ToHtmlAsync(options, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(converted.Report, stream, OfficeConversionOutput.Text(converted.Value), cancellationToken).ConfigureAwait(false);
    }
}
