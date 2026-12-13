namespace OfficeIMO.Reporting.Rtf;

/// <summary>Controls RTF export of a report.</summary>
public sealed class ReportRtfExportOptions : OfficeOutputOptions {
    /// <summary>Creates an independent copy of these settings.</summary>
    public ReportRtfExportOptions Clone() => (ReportRtfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ReportRtfExportOptions();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
    }

    internal static ReportRtfExportOptions CreateEffective(ReportRtfExportOptions? options) {
        var effective = options?.Clone() ?? new ReportRtfExportOptions();
        effective.Validate();
        return effective;
    }
}
