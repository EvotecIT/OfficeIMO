namespace OfficeIMO.Jupyter.Word;

/// <summary>Controls the content of an editable Word report from saved notebook cells.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.Culture"/> formats the values written on charts drawn from saved specifications; null keeps
/// them invariant. Saved text is written as stored. The conversion reports no progress, so
/// <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class JupyterWordExportOptions : OfficeOutputOptions {
    /// <summary>Includes code inputs independently of the saved output.</summary>
    public bool IncludeCode { get; set; } = true;

    /// <summary>Includes saved outputs from code cells without executing the notebook.</summary>
    public bool IncludeOutputs { get; set; } = true;

    /// <summary>Includes the notebook's saved execution counts.</summary>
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

    /// <summary>Optional visible report title.</summary>
    public string? Title { get; set; }

    /// <summary>Optional visible report author.</summary>
    public string? Author { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public JupyterWordExportOptions Clone() => (JupyterWordExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new JupyterWordExportOptions {
            IncludeCode = IncludeCode,
            IncludeOutputs = IncludeOutputs,
            IncludeExecutionCounts = IncludeExecutionCounts,
            IncludeHidden = IncludeHidden,
            Title = Title,
            Author = Author
        };
        JupyterHiddenParts.CopyTags(HiddenTags, copy.HiddenTags);
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("Jupyter to Word reports no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy an entry point works on.</summary>
    internal static JupyterWordExportOptions CreateEffective(JupyterWordExportOptions? options) {
        JupyterWordExportOptions effective = options?.Clone() ?? new JupyterWordExportOptions();
        effective.Validate();
        return effective;
    }
}
