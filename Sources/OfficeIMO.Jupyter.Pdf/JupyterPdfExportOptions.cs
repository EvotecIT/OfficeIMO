using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Jupyter.Markdown;

namespace OfficeIMO.Jupyter.Pdf;

/// <summary>Controls presentation and layout when converting saved notebook cells to PDF.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> and the other shared settings on this object apply to the whole call.
/// <see cref="OfficeOutputOptions.Culture"/> formats the values written on charts; null keeps them invariant. Saved text is
/// written as stored. The route reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class JupyterPdfExportOptions : OfficeOutputOptions {
    private MarkdownPdfExportOptions _markdownOptions = new MarkdownPdfExportOptions();

    /// <summary>Includes code inputs. This setting is independent of saved outputs.</summary>
    public bool IncludeCode { get; set; } = true;

    /// <summary>Includes saved notebook outputs. Cells are never executed during conversion.</summary>
    public bool IncludeOutputs { get; set; } = true;

    /// <summary>Includes stored execution counts alongside the corresponding inputs and results.</summary>
    public bool IncludeExecutionCounts { get; set; } = true;

    /// <summary>
    /// Shared PDF layout, pagination, fonts, metadata and image limits; the title and author in
    /// <c>MarkdownOptions.PdfOptions.Metadata</c> set the PDF document information and are shown above the first cell. Notebook export always disables file and remote image resolution and
    /// front matter. The shared settings of this <see cref="JupyterPdfExportOptions"/> (loss policy, file conflict, culture,
    /// progress and output byte limit) replace the ones on this nested object for the call.
    /// </summary>
    public MarkdownPdfExportOptions MarkdownOptions {
        get => _markdownOptions;
        set => _markdownOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent snapshot of the notebook export and layout settings.</summary>
    public JupyterPdfExportOptions Clone() => (JupyterPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new JupyterPdfExportOptions {
            IncludeCode = IncludeCode,
            IncludeOutputs = IncludeOutputs,
            IncludeExecutionCounts = IncludeExecutionCounts,
            MarkdownOptions = _markdownOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("Jupyter to PDF reports no progress, so Progress must stay null.", nameof(Progress));
        _markdownOptions.Validate();
    }

    /// <summary>The validated copy an entry point works on; the nested Markdown options take this object's shared settings.</summary>
    internal static JupyterPdfExportOptions CreateEffective(JupyterPdfExportOptions? options) {
        JupyterPdfExportOptions effective = (options ?? new JupyterPdfExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective._markdownOptions);
        effective.Validate();
        return effective;
    }

    internal JupyterMarkdownExportOptions CreateProjectionOptions() => new JupyterMarkdownExportOptions {
        IncludeCode = IncludeCode,
        IncludeOutputs = IncludeOutputs,
        IncludeExecutionCounts = IncludeExecutionCounts,
        // A notebook shows its document title and author above the first cell, as it always has.
        Title = MarkdownOptions.PdfOptions.Properties.Title,
        Author = MarkdownOptions.PdfOptions.Properties.Author,
        MaxImageBytes = MarkdownOptions.MaxDataUriImageBytes,
        Culture = Culture
    };
}
