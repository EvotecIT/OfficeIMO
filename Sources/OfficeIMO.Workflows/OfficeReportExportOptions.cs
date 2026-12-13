using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;

namespace OfficeIMO.Workflows;

/// <summary>The rows, parameter values and output choices for exporting a report file.</summary>
public sealed class OfficeReportExportOptions : OfficeOutputOptions {
    /// <summary>New settings with lower size limits for reports and data from outside sources. Change them freely.</summary>
    public static OfficeReportExportOptions UntrustedDefaults => new() {
        Crystal = CrystalReportLoadOptions.UntrustedDefaults, UseUntrustedLimits = true
    };

    /// <summary>Gets or sets a JSON file with the rows, and optionally the parameter values.</summary>
    /// <remarks>
    /// The file holds <c>{"datasets":{"Sales":[{"Region":"North","Amount":10}]},"parameters":{"Year":2026}}</c>.
    /// A report with one dataset also accepts a plain array of rows.
    /// </remarks>
    public string? DataPath { get; set; }

    /// <summary>Gets or sets the rows by dataset name. A report with one dataset also accepts a single entry with any name.</summary>
    /// <remarks>Fields the report does not read are ignored, and text is converted to the column type with invariant formatting. Cannot be combined with <see cref="DataPath"/>.</remarks>
    public IReadOnlyDictionary<string, IEnumerable<IReadOnlyDictionary<string, object?>>>? Data { get; set; }

    /// <summary>Gets or sets the parameter values by name. Text is converted to the parameter type with invariant formatting.</summary>
    public IReadOnlyDictionary<string, object?>? Parameters { get; set; }

    /// <summary>Gets the settings for Crystal reports, including the format key and whether to use the saved rows. RDL and RDLC files accept only the defaults for those two.</summary>
    public CrystalReportLoadOptions Crystal { get; private set; } = new();

    /// <summary>Gets or sets the dataset written to a CSV file. Required when the report has several.</summary>
    public string? DatasetName { get; set; }

    /// <summary>Gets or sets what an Excel workbook contains.</summary>
    public ReportExcelLayout ExcelLayout { get; set; }

    /// <summary>Gets or sets whether an HTML file keeps the report pages or adapts to the window.</summary>
    public ReportHtmlLayout HtmlLayout { get; set; }

    /// <summary>Gets or sets a check that runs before rendering and again before the file is published.</summary>
    public IOfficePublicationGuard? PublicationGuard { get; set; }

    internal bool UseUntrustedLimits { get; private set; }

    /// <summary>Creates an independent copy of these settings. The rows and parameter values are shared, not copied.</summary>
    public OfficeReportExportOptions Clone() => (OfficeReportExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OfficeReportExportOptions {
            DataPath = DataPath, Data = Data, Parameters = Parameters, Crystal = Crystal.Clone(), DatasetName = DatasetName,
            ExcelLayout = ExcelLayout, HtmlLayout = HtmlLayout, PublicationGuard = PublicationGuard, UseUntrustedLimits = UseUntrustedLimits
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (!Enum.IsDefined(typeof(ReportExcelLayout), ExcelLayout)) throw new ArgumentOutOfRangeException(nameof(ExcelLayout));
        if (!Enum.IsDefined(typeof(ReportHtmlLayout), HtmlLayout)) throw new ArgumentOutOfRangeException(nameof(HtmlLayout));
    }

    internal static OfficeReportExportOptions CreateEffective(OfficeReportExportOptions? options) {
        var effective = options?.Clone() ?? new OfficeReportExportOptions();
        effective.Validate();
        return effective;
    }
}
