using OfficeIMO.Drawing;

namespace OfficeIMO.Workflows;

/// <summary>Controls a Project report written to HTML.</summary>
/// <remarks>The report writes invariant values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/> and
/// <see cref="OfficeOutputOptions.Progress"/> must stay null.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class ProjectHtmlExportOptions : OfficeOutputOptions {
    /// <summary>Fonts and text shaping used to measure and draw the charts. Null uses the fonts built into OfficeIMO.</summary>
    public OfficeRenderingProfile? Typography { get; set; }

    /// <summary>Creates an independent copy of these settings.</summary>
    public ProjectHtmlExportOptions Clone() => (ProjectHtmlExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ProjectHtmlExportOptions { Typography = Typography };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Project to HTML");
        if (Progress != null) throw new ArgumentException("Project to HTML export reports no progress, so Progress must stay null.", nameof(Progress));
    }
}
