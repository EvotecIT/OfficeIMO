namespace OfficeIMO.Reporting.Excel;

/// <summary>Controls Excel export of a report.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReportExcelExportOptions : OfficeOutputOptions {
    /// <summary>Whether the workbook holds the rows or looks like the report pages. Defaults to <see cref="ReportExcelLayout.Data"/>.</summary>
    public ReportExcelLayout Layout { get; set; }

    /// <summary>Creates an independent copy of these settings.</summary>
    public ReportExcelExportOptions Clone() => (ReportExcelExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ReportExcelExportOptions { Layout = Layout };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (!Enum.IsDefined(typeof(ReportExcelLayout), Layout)) throw new ArgumentOutOfRangeException(nameof(Layout));
    }

    internal static ReportExcelExportOptions CreateEffective(ReportExcelExportOptions? options) {
        var effective = options?.Clone() ?? new ReportExcelExportOptions();
        effective.Validate();
        return effective;
    }
}
