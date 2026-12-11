using OfficeIMO.Drawing;

namespace OfficeIMO.Workflows;

/// <summary>Controls chart pages and editable data in Word and PowerPoint reports.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ProjectOfficeReportOptions {
    /// <summary>Include rendered charts for visual views. Table views already contain editable tables and are not duplicated as pictures.</summary>
    public bool IncludeCharts { get; set; } = true;
    /// <summary>Include editable report values and supplemental tables. A Table view always retains its primary editable content.</summary>
    public bool IncludeDataTables { get; set; } = true;
    private ProjectImageExportOptions _images = new();

    /// <summary>Chart image density and font configuration. Charts are always PNG. <see cref="OfficeImageExportOptions.Scale"/> 1 is 96 DPI;
    /// use <see cref="OfficeImageExportQualityExtensions.UseQuality{T}"/> with <see cref="OfficeImageExportQuality.Print"/> for 300 DPI charts.</summary>
    public ProjectImageExportOptions Images {
        get => _images;
        set => _images = value ?? throw new ArgumentNullException(nameof(value));
    }
}
