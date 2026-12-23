using OfficeIMO.Markdown;
using OfficeIMO.Jupyter.Markdown;

namespace OfficeIMO.Jupyter.Html;

/// <summary>Controls the presentation of stored notebook content in offline HTML.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.Culture"/> formats the values written on charts drawn from saved specifications and in their
/// inspection labels; null keeps them invariant. Saved text and widget values are written as stored. The conversion reports no
/// progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null. The loss policy, file conflict, culture and output
/// limit of these options apply to the whole conversion and replace the ones on the nested options.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class JupyterHtmlExportOptions : OfficeOutputOptions {
    private JupyterMarkdownExportOptions _projectionOptions = new JupyterMarkdownExportOptions();
    private MarkdownHtmlExportOptions _htmlOptions = new MarkdownHtmlExportOptions {
        DocumentOutput = { Shell = OfficeHtmlShell.Document },
        Style = OfficeHtmlStyle.Clean,
        AssetMode = MarkdownAssetMode.Offline,
        RawHtmlHandling = MarkdownRawHtmlHandling.Escape,
        BlockExternalHttpImages = true
    };

    /// <summary>Notebook content selection, titles, and image limits.</summary>
    public JupyterMarkdownExportOptions ProjectionOptions {
        get => _projectionOptions;
        set => _projectionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// How the HTML is written. New options write a complete offline page in the clean style, escape raw HTML from the notebook and
    /// block images from the web. Change these settings in place to keep the others; an object assigned here replaces them all.
    /// </summary>
    public MarkdownHtmlExportOptions HtmlOptions {
        get => _htmlOptions;
        set => _htmlOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Renders supported saved Jupyter widgets as offline browser controls.</summary>
    public bool IncludeInteractiveWidgets { get; set; }

    /// <summary>Adds offline zoom, pan and inspection of values to supported saved chart specifications.</summary>
    public bool IncludeInteractiveCharts { get; set; }

    /// <summary>Creates an independent copy. Callbacks and render extensions are shared.</summary>
    public JupyterHtmlExportOptions Clone() => (JupyterHtmlExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new JupyterHtmlExportOptions {
            ProjectionOptions = _projectionOptions.Clone(),
            HtmlOptions = _htmlOptions.Clone(),
            IncludeInteractiveWidgets = IncludeInteractiveWidgets,
            IncludeInteractiveCharts = IncludeInteractiveCharts
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("Jupyter to HTML reports no progress, so Progress must stay null.", nameof(Progress));
        _projectionOptions.Validate();
        _htmlOptions.Validate();
    }

    /// <summary>The validated copy an entry point works on. <paramref name="path"/> is the HTML file of a path save.</summary>
    internal static JupyterHtmlExportOptions CreateEffective(JupyterHtmlExportOptions? options, string? path = null) {
        JupyterHtmlExportOptions effective = options?.Clone() ?? new JupyterHtmlExportOptions();
        effective.CopyOutputOptionsTo(effective._projectionOptions);
        effective.CopyOutputOptionsTo(effective._htmlOptions);
        // The projection draws the charts; the HTML writer has no values to format.
        effective._htmlOptions.Culture = null;
        effective.Validate();
        // The loss policy applies to the findings of every stage together.
        effective._projectionOptions.LossPolicy = OfficeLossPolicy.Report;
        effective._htmlOptions.LossPolicy = OfficeLossPolicy.Report;
        OfficeHtmlStylesheetFile.Bind(effective._htmlOptions.DocumentOutput, path, effective.FileConflict);
        return effective;
    }
}
