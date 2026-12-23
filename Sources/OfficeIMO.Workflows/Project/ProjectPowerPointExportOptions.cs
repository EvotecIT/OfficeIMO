using OfficeIMO.Drawing;

namespace OfficeIMO.Workflows;

/// <summary>Controls a Project report written to PowerPoint.</summary>
/// <remarks>Page size and margins come from the report view. <see cref="OfficeOutputOptions.Culture"/>
/// formats the dates, work hours, costs and lags of the tables and chart pictures, in place of a culture set on <see cref="Images"/>;
/// null keeps the tables invariant and leaves the pictures to the culture of <see cref="Images"/>. No progress is reported, so <see cref="OfficeOutputOptions.Progress"/> must stay null.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class ProjectPowerPointExportOptions : OfficeOutputOptions, IProjectOfficeReportOptions {
    private ProjectImageExportOptions _images = new();

    /// <summary>Include a picture of each chart page. Table reports have no charts.</summary>
    public bool IncludeCharts { get; set; } = true;

    /// <summary>Include the report values as editable tables. Table reports always do.</summary>
    public bool IncludeDataTables { get; set; } = true;

    /// <summary>Resolution and fonts of the chart pictures, which are always PNG. <see cref="OfficeImageExportOptions.Scale"/> 1 is 96 DPI;
    /// use <see cref="OfficeImageExportQualityExtensions.Quality{T}"/> with <see cref="OfficeImageExportQuality.Print"/> for 300 DPI.</summary>
    public ProjectImageExportOptions Images {
        get => _images;
        set => _images = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings, including the picture settings.</summary>
    public ProjectPowerPointExportOptions Clone() => (ProjectPowerPointExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ProjectPowerPointExportOptions { IncludeCharts = IncludeCharts, IncludeDataTables = IncludeDataTables, Images = Images.Clone() };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("Project reports have no progress steps, so Progress must stay null.", nameof(Progress));
        if (!IncludeCharts && !IncludeDataTables) throw new ArgumentException("Select charts, data tables, or both.", nameof(IncludeCharts));
        Images.Validate();
    }
}
