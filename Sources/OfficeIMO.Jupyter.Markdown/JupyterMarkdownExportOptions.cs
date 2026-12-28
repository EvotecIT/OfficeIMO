using OfficeIMO.Markdown;

namespace OfficeIMO.Jupyter.Markdown;

/// <summary>Controls presentation of stored notebook cells and outputs in Markdown.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.Culture"/> formats the values written on charts drawn from saved specifications; null keeps
/// them invariant. Saved text and execution counts are written as stored. The conversion reports no progress, so
/// <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class JupyterMarkdownExportOptions : OfficeOutputOptions {
    /// <summary>Includes code inputs. This setting is independent of saved outputs.</summary>
    public bool IncludeCode { get; set; } = true;

    /// <summary>Includes saved notebook outputs. Cells are never executed during conversion.</summary>
    public bool IncludeOutputs { get; set; } = true;

    /// <summary>Includes stored execution counts alongside the corresponding inputs and results.</summary>
    public bool IncludeExecutionCounts { get; set; } = true;

    /// <summary>
    /// Shows the inputs and outputs that are hidden in Jupyter or carry one of the <see cref="HiddenTags"/>. By default they are
    /// left out.
    /// </summary>
    public bool IncludeHidden { get; set; }

    /// <summary>
    /// Cell tags that leave out a cell or a part of it, with the names common in Jupyter publishing tools, such as
    /// <c>remove_cell</c>, <c>remove_input</c>, <c>hide_input</c> and <c>remove_output</c>. Add, change or remove tags as needed.
    /// </summary>
    public IDictionary<string, JupyterCellParts> HiddenTags { get; } = JupyterHiddenParts.CreateDefaultTags();

    /// <summary>
    /// Copies Markdown cell text as authored in text and file exports, including HTML and links.
    /// Cell-local attachment data is reported as omitted. Typed Markdown projections are still normalized.
    /// </summary>
    public bool PreserveMarkdownSource { get; set; }

    /// <summary>Shows an explicit title above the notebook content.</summary>
    public string? Title { get; set; }

    /// <summary>Shows an explicit author label above the notebook content.</summary>
    public string? Author { get; set; }

    /// <summary>Maximum decoded size, in bytes, of each notebook image or attachment.</summary>
    public int MaxImageBytes { get; set; } = 5 * 1024 * 1024;

    /// <summary>The result is Markdown or HTML, so raw cells in those formats and GIF and WebP pictures suit it as they are.</summary>
    internal bool WebTarget { get; set; } = true;
    internal Func<JupyterOutput, string, IMarkdownBlock?>? OutputRenderer { get; set; }
    internal Func<JupyterChartPreview, string, IMarkdownBlock?>? ChartRenderer { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public JupyterMarkdownExportOptions Clone() => (JupyterMarkdownExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new JupyterMarkdownExportOptions {
            IncludeCode = IncludeCode,
            IncludeOutputs = IncludeOutputs,
            IncludeExecutionCounts = IncludeExecutionCounts,
            IncludeHidden = IncludeHidden,
            PreserveMarkdownSource = PreserveMarkdownSource,
            Title = Title,
            Author = Author,
            MaxImageBytes = MaxImageBytes,
            WebTarget = WebTarget,
            OutputRenderer = OutputRenderer,
            ChartRenderer = ChartRenderer
        };
        JupyterHiddenParts.CopyTags(HiddenTags, copy.HiddenTags);
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("Jupyter to Markdown reports no progress, so Progress must stay null.", nameof(Progress));
        if (MaxImageBytes < 1) throw new ArgumentOutOfRangeException(nameof(MaxImageBytes), MaxImageBytes, "MaxImageBytes must be positive.");
    }

    /// <summary>The validated copy an entry point works on.</summary>
    internal static JupyterMarkdownExportOptions CreateEffective(JupyterMarkdownExportOptions? options) {
        JupyterMarkdownExportOptions effective = options?.Clone() ?? new JupyterMarkdownExportOptions();
        effective.Validate();
        return effective;
    }
}
