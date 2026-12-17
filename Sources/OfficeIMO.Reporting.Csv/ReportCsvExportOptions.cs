namespace OfficeIMO.Reporting.Csv;

/// <summary>Controls CSV export of one report dataset.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReportCsvExportOptions : OfficeOutputOptions {
    /// <summary>The dataset to write. Null writes the only dataset of a report that has just one.</summary>
    public string? DatasetName { get; set; }

    /// <summary>Creates an independent copy of these settings.</summary>
    public ReportCsvExportOptions Clone() => (ReportCsvExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ReportCsvExportOptions { DatasetName = DatasetName };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
    }

    internal static ReportCsvExportOptions CreateEffective(ReportCsvExportOptions? options) {
        var effective = options?.Clone() ?? new ReportCsvExportOptions();
        effective.Validate();
        return effective;
    }
}
