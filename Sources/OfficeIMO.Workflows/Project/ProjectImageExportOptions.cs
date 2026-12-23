using OfficeIMO.Drawing;

namespace OfficeIMO.Workflows;

/// <summary>Project report image settings. Report pages are measured in points; <see cref="OfficeImageExportOptions.Scale"/> 1 is 96 DPI.</summary>
/// <remarks>Use <see cref="OfficeImageExportQualityExtensions.Quality{T}"/> with <see cref="OfficeImageExportQuality.Print"/> for 300 DPI report images.
/// When <see cref="OfficeImageExportOptions.TextShapingProvider"/> is null, report text uses OfficeIMO's managed shaper.
/// <see cref="OfficeOutputOptions.Culture"/> formats the dates, work hours, costs and lags of the report; null keeps them invariant.</remarks>
public sealed class ProjectImageExportOptions : OfficeImageExportOptions {
    /// <summary>Creates report image options with the shared defaults.</summary>
    public ProjectImageExportOptions() {
    }

    /// <summary>Project drawings use 72 points per inch.</summary>
    protected override double LogicalUnitsPerInch => 72D;

    /// <inheritdoc />
    internal override bool FormatsCultureValues => true;

    /// <summary>Creates an independent copy of these settings. Values are validated when an export uses them.</summary>
    public new ProjectImageExportOptions Clone() => (ProjectImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() => CopyImageExportOptionsTo(new ProjectImageExportOptions());

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
    }
}
