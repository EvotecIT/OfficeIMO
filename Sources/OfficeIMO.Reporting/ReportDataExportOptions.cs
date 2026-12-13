namespace OfficeIMO.Reporting;

/// <summary>Controls JSON and XML data export.</summary>
/// <remarks><see cref="OfficeOutputOptions.Culture"/> affects text that report formulas produce; numbers and dates are always written in a neutral format.</remarks>
public sealed class ReportDataExportOptions : OfficeOutputOptions {
    /// <summary>Creates an independent copy of these settings.</summary>
    public ReportDataExportOptions Clone() => (ReportDataExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ReportDataExportOptions();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
    }

    internal static ReportDataExportOptions CreateEffective(ReportDataExportOptions? options) {
        var effective = options?.Clone() ?? new ReportDataExportOptions();
        effective.Validate();
        return effective;
    }
}
