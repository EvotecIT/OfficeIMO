namespace OfficeIMO.Reporting.Pdf;

/// <summary>Controls PDF export of a report.</summary>
public sealed class ReportPdfExportOptions : OfficeOutputOptions {
    /// <summary>Creates an independent copy of these settings.</summary>
    public ReportPdfExportOptions Clone() => (ReportPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ReportPdfExportOptions();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
    }

    internal static ReportPdfExportOptions CreateEffective(ReportPdfExportOptions? options) {
        var effective = options?.Clone() ?? new ReportPdfExportOptions();
        effective.Validate();
        return effective;
    }
}
