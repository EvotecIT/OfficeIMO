namespace OfficeIMO.Workflows;

/// <summary>Controls a Project report or table export written to Excel.</summary>
/// <remarks>Dates, work hours and costs are typed cells. <see cref="OfficeOutputOptions.Culture"/> formats the dependency lags of
/// a report, which are text; null keeps them invariant. A table export writes interchange text and rejects a culture. No progress
/// is reported, so <see cref="OfficeOutputOptions.Progress"/> must stay null.</remarks>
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

    /// <summary>Validates a table export, whose cells hold invariant text that can be imported again.</summary>
    internal void ValidateTables() {
        RejectCulture("Project table");
        Validate();
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("Project to Excel export reports no progress, so Progress must stay null.", nameof(Progress));
    }
}
