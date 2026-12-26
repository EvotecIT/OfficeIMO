using System.Diagnostics;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Markdown;

public partial class MarkdownDocument {
    /// <summary>Converts Markdown to HTML text using the requested fragment or document options.</summary>
    public string ToHtml(MarkdownHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        MarkdownHtmlExportOptions effective = MarkdownHtmlExportOptions.CreateEffective(options);
        // Diagnostics are collected only when someone receives them or a loss has to fail the conversion.
        return effective.LossPolicy == OfficeLossPolicy.Fail || effective.OnReport != null
            ? RenderReportedHtml(effective)
            : OfficeOutputBytes.Check(HtmlRenderer.ReadOutput(RenderHtmlUnreported(effective), effective), null, effective);
    }

    private string RenderReportedHtml(MarkdownHtmlExportOptions effective) =>
        OfficeReportDelivery.Run(effective, (out OfficeConversionReport report) => RenderHtml(effective, out report));

    /// <summary>Converts Markdown to HTML text and returns its fidelity report.</summary>
    internal string ToHtml(MarkdownHtmlExportOptions? options, out OfficeConversionReport report) =>
        RenderHtml(MarkdownHtmlExportOptions.CreateEffective(options), out report);

    /// <summary>Asynchronously converts Markdown to HTML text with its fidelity report.</summary>
    public Task<OfficeConversionResult<string>> ToHtmlAsync(MarkdownHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        MarkdownHtmlExportOptions effective = MarkdownHtmlExportOptions.CreateEffective(options);
        return Task.Run(() => {
            string html = RenderHtml(effective, out OfficeConversionReport report);
            cancellationToken.ThrowIfCancellationRequested();
            return new OfficeConversionResult<string>(html, report);
        }, cancellationToken);
    }

    /// <summary>Renders only the content, for a host page that already carries the styles and scripts.</summary>
    internal string ToHtmlBody(MarkdownHtmlExportOptions? options = null) =>
        HtmlRenderer.RenderBody(this, MarkdownHtmlExportOptions.CreateEffective(options));

    // A file opened in a browser needs a doctype and charset rather than a bare fragment.
    private static MarkdownHtmlExportOptions CreateFileDocumentOptions() => new MarkdownHtmlExportOptions {
        DocumentOutput = { Shell = OfficeHtmlShell.Document }
    };

    /// <summary>The document's own title for an HTML page: the first level-one heading, the fallback, then the source file name.</summary>
    internal string ResolveHtmlTitle(string? fallback) {
        foreach (IMarkdownBlock block in Blocks) {
            if (block is HeadingBlock heading && heading.Level == 1 && !string.IsNullOrWhiteSpace(heading.Text)) {
                return heading.Text.Trim();
            }
        }

        return fallback ?? (string.IsNullOrEmpty(FilePath) ? "Document" : Path.GetFileNameWithoutExtension(FilePath));
    }

    private string RenderHtml(MarkdownHtmlExportOptions operation, out OfficeConversionReport report) {
        string html = CollectFindings(operation, () => HtmlRenderer.Render(this, operation), out OfficeConversionReport findings);
        return OfficeConversionOutput.CompleteText(html, findings, operation, null, out report);
    }

    private T CollectFindings<T>(MarkdownHtmlExportOptions operation, Func<T> render, out OfficeConversionReport findings) {
        var timer = Stopwatch.StartNew();
        var diagnostics = new List<OfficeDiagnostic>();
        Action<OfficeDiagnostic>? caller = operation.DiagnosticSink;
        operation.DiagnosticSink = diagnostic => { diagnostics.Add(diagnostic); caller?.Invoke(diagnostic); };
        T html = render();
        findings = new OfficeConversionReport("Markdown", "Html", itemsWritten: Blocks.Count,
            elapsed: timer.Elapsed, diagnostics: diagnostics);
        return html;
    }

    /// <summary>Writes HTML to a file, with the stylesheet beside it when <see cref="OfficeHtmlStyleDelivery.ExternalFile"/> asks for one.</summary>
    /// <remarks>Without options the file is a complete HTML document without a presentation stylesheet. Pass options to select a theme, style, or fragment output.</remarks>
#pragma warning disable RS0026 // The required string or Stream first argument keeps the path and stream overloads unambiguous.
    public OfficeConversionReport SaveAsHtml(string path, MarkdownHtmlExportOptions? options = null,
#pragma warning restore RS0026
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        MarkdownHtmlExportOptions effective = MarkdownHtmlExportOptions.CreateEffective(options ?? CreateFileDocumentOptions(), path);
        string html = RenderHtml(effective, out OfficeConversionReport report);
        return OfficeConversionOutput.SaveHtml(report, path, OfficeConversionOutput.Text(html), effective.DocumentOutput, effective, cancellationToken);
    }

    /// <summary>Writes HTML to a caller-owned stream. A stylesheet file requires a path destination.</summary>
    /// <remarks>Without options the stream receives the same complete HTML document as a file save.</remarks>
#pragma warning disable RS0026 // The required string or Stream first argument keeps the path and stream overloads unambiguous.
    public OfficeConversionReport SaveAsHtml(Stream stream, MarkdownHtmlExportOptions? options = null,
#pragma warning restore RS0026
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        MarkdownHtmlExportOptions effective = MarkdownHtmlExportOptions.CreateEffective(options ?? CreateFileDocumentOptions());
        string html = RenderHtml(effective, out OfficeConversionReport report);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(html), effective, cancellationToken);
    }

    /// <summary>Asynchronously writes HTML to a file, with the stylesheet beside it when <see cref="OfficeHtmlStyleDelivery.ExternalFile"/> asks for one.</summary>
    /// <remarks>Without options the file is a complete HTML document without a presentation stylesheet. Pass options to select a theme, style, or fragment output.</remarks>
    public async Task<OfficeConversionReport> SaveAsHtmlAsync(string path, MarkdownHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        MarkdownHtmlExportOptions effective = MarkdownHtmlExportOptions.CreateEffective(options ?? CreateFileDocumentOptions(), path);
        string html = RenderHtml(effective, out OfficeConversionReport report);
        return await OfficeConversionOutput.SaveHtmlAsync(report, path, OfficeConversionOutput.Text(html), effective.DocumentOutput, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes HTML to <paramref name="stream"/> as a save to <paramref name="destinationPath"/> would, with its stylesheet handed to the current conversion sidecars.</summary>
    internal async Task<OfficeConversionReport> SaveAsHtmlForDestinationAsync(Stream stream, string destinationPath, MarkdownHtmlExportOptions? options,
        CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        cancellationToken.ThrowIfCancellationRequested();
        MarkdownHtmlExportOptions effective = MarkdownHtmlExportOptions.CreateEffective(options ?? CreateFileDocumentOptions(), destinationPath);
        string html = RenderHtml(effective, out OfficeConversionReport report);
        return await OfficeConversionOutput.SaveHtmlForDestinationAsync(report, stream, OfficeConversionOutput.Text(html), effective.DocumentOutput, effective,
            cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes HTML to a caller-owned stream.</summary>
    /// <remarks>Without options the stream receives the same complete HTML document as a file save.</remarks>
    public async Task<OfficeConversionReport> SaveAsHtmlAsync(Stream stream, MarkdownHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        MarkdownHtmlExportOptions effective = MarkdownHtmlExportOptions.CreateEffective(options ?? CreateFileDocumentOptions());
        string html = RenderHtml(effective, out OfficeConversionReport report);
        return await OfficeConversionOutput.SaveAsync(report, stream, OfficeConversionOutput.Text(html), effective, cancellationToken).ConfigureAwait(false);
    }
}
