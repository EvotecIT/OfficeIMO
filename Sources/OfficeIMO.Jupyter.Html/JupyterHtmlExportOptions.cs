using OfficeIMO.Markdown;
using OfficeIMO.Jupyter.Markdown;

namespace OfficeIMO.Jupyter.Html;

/// <summary>Controls the presentation of stored notebook content in offline HTML.</summary>
[PowerForge.Fluent.Fluent]
public sealed class JupyterHtmlExportOptions {
    private JupyterMarkdownExportOptions _projectionOptions = new JupyterMarkdownExportOptions();

    /// <summary>Notebook content selection, titles, and image limits.</summary>
    public JupyterMarkdownExportOptions ProjectionOptions {
        get => _projectionOptions;
        set => _projectionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Produces an HTML fragment without a document envelope.</summary>
    public bool Fragment { get; set; }

    /// <summary>Built-in presentation style. Standalone documents embed the stylesheet.</summary>
    public MarkdownHtmlStyle Style { get; set; } = MarkdownHtmlStyle.Clean;

    /// <summary>Renders supported saved Jupyter widgets as offline browser controls.</summary>
    public bool IncludeInteractiveWidgets { get; set; }

    /// <summary>Enables offline zoom, pan and inspection of values in supported saved chart specifications.</summary>
    public bool IncludeInteractiveCharts { get; set; }

    /// <summary>Rejects the result if a completed stage reports fidelity loss.</summary>
    public bool FailOnLoss { get; set; }

    /// <summary>Creates an independent snapshot of the conversion options.</summary>
    public JupyterHtmlExportOptions Clone() => new JupyterHtmlExportOptions {
        ProjectionOptions = ProjectionOptions.Clone(),
        Fragment = Fragment,
        Style = Style,
        IncludeInteractiveWidgets = IncludeInteractiveWidgets,
        IncludeInteractiveCharts = IncludeInteractiveCharts,
        FailOnLoss = FailOnLoss
    };
}
