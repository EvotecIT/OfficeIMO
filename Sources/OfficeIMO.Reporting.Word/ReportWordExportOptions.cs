namespace OfficeIMO.Reporting.Word;

/// <summary>Controls Word export of a report.</summary>
public sealed class ReportWordExportOptions : OfficeOutputOptions {
    /// <summary>Creates an independent copy of these settings.</summary>
    public ReportWordExportOptions Clone() => (ReportWordExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ReportWordExportOptions();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
    }

    internal static ReportWordExportOptions CreateEffective(ReportWordExportOptions? options) {
        var effective = options?.Clone() ?? new ReportWordExportOptions();
        effective.Validate();
        return effective;
    }
}
