using OfficeIMO.Core;

namespace OfficeIMO.Jupyter;

/// <summary>Controls how a notebook is serialized as nbformat 4.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>, as on every save.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves and <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the encoded output.
/// <see cref="OfficeLossPolicy.Report"/> accepts the normalization losses the document reports, including version 3 worksheet flattening; structure validation still applies.
/// Jupyter Notebook saves format no culture-dependent values and report no progress, so <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class JupyterSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options with the defaults.</summary>
    public JupyterSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>Gets or sets whether JSON is indented for review. The default is true.</summary>
    public bool Indented { get; set; } = true;

    /// <summary>Allows preserved source fields with reported structural defects. Authored fields are still validated.</summary>
    public bool PreserveMalformedSource { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public JupyterSaveOptions Clone() => (JupyterSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new JupyterSaveOptions {
            Indented = Indented,
            PreserveMalformedSource = PreserveMalformedSource
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Jupyter Notebook");
        if (Progress != null) throw new ArgumentException("Jupyter Notebook saves report no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static JupyterSaveOptions Snapshot(JupyterSaveOptions? options) {
        JupyterSaveOptions copy = options?.Clone() ?? new JupyterSaveOptions();
        copy.Validate();
        return copy;
    }
}
