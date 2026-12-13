namespace OfficeIMO.Workflows;

/// <summary>Controls a Project report or table export written to Excel.</summary>
/// <remarks>Cells hold typed values, so <see cref="OfficeOutputOptions.Culture"/> must stay null. No progress is reported,
/// so <see cref="OfficeOutputOptions.Progress"/> must stay null too.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class ProjectExcelExportOptions : OfficeOutputOptions {
    /// <summary>Creates an independent copy of these settings.</summary>
    public ProjectExcelExportOptions Clone() => (ProjectExcelExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ProjectExcelExportOptions();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Project to Excel");
        if (Progress != null) throw new ArgumentException("Project to Excel export reports no progress, so Progress must stay null.", nameof(Progress));
    }
}
