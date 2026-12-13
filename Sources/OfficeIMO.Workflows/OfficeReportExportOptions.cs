using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;

namespace OfficeIMO.Workflows;

/// <summary>The rows, parameter values and output choices for exporting a report file.</summary>
public sealed class OfficeReportExportOptions {
    /// <summary>New settings with lower size limits for reports and data from outside sources. Change them freely.</summary>
    public static OfficeReportExportOptions UntrustedDefaults => new() { UseUntrustedLimits = true };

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

    /// <summary>Gets or sets whether a Crystal report uses the rows saved in the file. Needs <see cref="CrystalFormatKey"/>.</summary>
    public bool UseSavedData { get; set; }

    /// <summary>Gets or sets the 16-byte key that decrypts encrypted Crystal reports. OfficeIMO does not include it.</summary>
    public byte[]? CrystalFormatKey { get; set; }

    /// <summary>Gets or sets the dataset written to a CSV file. Required when the report has several.</summary>
    public string? DatasetName { get; set; }

    /// <summary>Gets or sets what an Excel workbook contains.</summary>
    public ReportExcelLayout ExcelLayout { get; set; }

    /// <summary>Gets or sets whether an HTML file keeps the report pages or adapts to the window.</summary>
    public ReportHtmlLayout HtmlLayout { get; set; }

    /// <summary>Gets or sets whether differences from the report fail the export or are listed in the result.</summary>
    public OfficeLossPolicy LossPolicy { get; set; } = OfficeLossPolicy.Report;

    /// <summary>Gets or sets what happens when the destination exists.</summary>
    public OfficeFileConflictPolicy FileConflict { get; set; }

    /// <summary>Gets or sets a check that runs before rendering and again before the file is published.</summary>
    public IOfficePublicationGuard? PublicationGuard { get; set; }

    internal bool UseUntrustedLimits { get; private set; }
}
