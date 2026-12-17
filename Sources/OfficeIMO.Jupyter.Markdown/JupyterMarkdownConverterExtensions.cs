using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Markdown;

namespace OfficeIMO.Jupyter.Markdown;

/// <summary>Projects static content from a Jupyter notebook to the typed Markdown model.</summary>
public static class JupyterMarkdownConverterExtensions {
    /// <summary>Projects prose, code and stored output according to the selected presentation options.</summary>
    public static MarkdownDocument ToMarkdown(this JupyterDocument notebook, JupyterMarkdownExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => notebook.ToMarkdown(options, out report, cancellationToken));

    /// <summary>Projects the notebook and reports fidelity findings at the source cell or output.</summary>
    internal static MarkdownDocument ToMarkdown(this JupyterDocument notebook, JupyterMarkdownExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        Project(notebook, options, preserveSource: false, out report, cancellationToken);

    /// <summary>Projects the notebook asynchronously and returns the model and fidelity report together.</summary>
    public static Task<OfficeConversionResult<MarkdownDocument>> ToMarkdownAsync(this JupyterDocument notebook,
        JupyterMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        JupyterMarkdownExportOptions effective = JupyterMarkdownExportOptions.CreateEffective(options);
        return OfficeConversionOutput.RunAsync(() =>
            (notebook.ToMarkdown(effective, out OfficeConversionReport report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Writes Markdown text, optionally preserving the exact source within Markdown cells.</summary>
    internal static string ToMarkdownText(this JupyterDocument notebook, JupyterMarkdownExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        JupyterMarkdownExportOptions effective = JupyterMarkdownExportOptions.CreateEffective(options);
        using MarkdownDocument projected = Project(notebook, effective, preserveSource: effective.PreserveMarkdownSource,
            out OfficeConversionReport source, cancellationToken);
        return OfficeConversionOutput.CompleteText(projected.ToMarkdown(options: null, cancellationToken), source, effective, null, out report);
    }

    /// <summary>Writes UTF-8 Markdown to a path and reports conversion findings.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this JupyterDocument notebook, string path,
        JupyterMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        JupyterMarkdownExportOptions effective = JupyterMarkdownExportOptions.CreateEffective(options);
        string content = notebook.ToMarkdownText(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, path, OfficeConversionOutput.Text(content), effective, cancellationToken);
    }

    /// <summary>Writes UTF-8 Markdown to a caller-owned stream and reports conversion findings.</summary>
    public static OfficeConversionReport SaveAsMarkdown(this JupyterDocument notebook, Stream stream,
        JupyterMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        JupyterMarkdownExportOptions effective = JupyterMarkdownExportOptions.CreateEffective(options);
        string content = notebook.ToMarkdownText(effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(content), effective, cancellationToken);
    }

    /// <summary>Writes UTF-8 Markdown to a path and reports conversion findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this JupyterDocument notebook, string path,
        JupyterMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        JupyterMarkdownExportOptions effective = JupyterMarkdownExportOptions.CreateEffective(options);
        string content = notebook.ToMarkdownText(effective, out OfficeConversionReport report, cancellationToken);
        return await OfficeConversionOutput.SaveAsync(report, path, OfficeConversionOutput.Text(content), effective, cancellationToken)
            .ConfigureAwait(false);
    }

    /// <summary>Writes UTF-8 Markdown to a caller-owned stream and reports conversion findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsMarkdownAsync(this JupyterDocument notebook, Stream stream,
        JupyterMarkdownExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        JupyterMarkdownExportOptions effective = JupyterMarkdownExportOptions.CreateEffective(options);
        string content = notebook.ToMarkdownText(effective, out OfficeConversionReport report, cancellationToken);
        return await OfficeConversionOutput.SaveAsync(report, stream, OfficeConversionOutput.Text(content), effective, cancellationToken)
            .ConfigureAwait(false);
    }

    private static MarkdownDocument Project(JupyterDocument notebook, JupyterMarkdownExportOptions? options, bool preserveSource,
        out OfficeConversionReport report, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(notebook);
        cancellationToken.ThrowIfCancellationRequested();
        JupyterMarkdownExportOptions operation = JupyterMarkdownExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        var projection = new JupyterMarkdownProjection(notebook, operation, cancellationToken);
        MarkdownDocument result = projection.Project(preserveSource);
        report = new OfficeConversionReport("Jupyter", "Markdown", itemsWritten: result.Blocks.Count,
            elapsed: timer.Elapsed, diagnostics: projection.Diagnostics);
        if (operation.LossPolicy == OfficeLossPolicy.Fail && report.HasLoss) {
            result.Dispose();
            report.ThrowIfLoss();
        }
        return result;
    }
}
