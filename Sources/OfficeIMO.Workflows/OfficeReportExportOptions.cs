using System.Globalization;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;

namespace OfficeIMO.Workflows;

/// <summary>The rows, parameter values and report-specific output choices for converting an RPT, RDL or RDLC file.</summary>
/// <remarks>
/// Pass it as <see cref="OfficeConversionOptions.RouteOptions"/> to <see cref="OfficeConverter"/> after
/// <see cref="OfficeWorkflow.RegisterConversions"/>. The destination's extension selects the format. The conversion options own
/// the loss policy, output limit, file conflict handling and publication guard. No query runs and no server is contacted.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OfficeReportExportOptions : IOfficeConversionRouteOptions {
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

    /// <summary>Gets or sets the culture for text that report formulas produce. Null uses the report's own language.</summary>
    [PowerForge.Fluent.NoFluent]
    public CultureInfo? Culture { get; set; }

    /// <summary>Gets or sets the dataset written to a CSV file. Required when the report has several.</summary>
    public string? DatasetName { get; set; }

    /// <summary>Gets or sets what an Excel workbook contains.</summary>
    public ReportExcelLayout ExcelLayout { get; set; }

    /// <summary>Gets or sets whether an HTML file keeps the report pages or adapts to the window.</summary>
    public ReportHtmlLayout HtmlLayout { get; set; }

    internal bool UseUntrustedLimits { get; private set; }

    // Hosts that limit which folders may be read open the data file themselves.
    internal Func<string, FileStream>? OpenDataFile { get; set; }

    /// <summary>Reads the rows and parameter values for a loaded report, to attach with <see cref="ReportDocument.WithData"/>.</summary>
    /// <param name="report">The report loaded with <see cref="CrystalReport.Load(string, CrystalReportLoadOptions?, CancellationToken)"/> or <c>RdlReport.Load</c>.</param>
    /// <param name="cancellationToken">Cancels reading.</param>
    /// <returns>The typed tables and parameter values. Empty when no rows or parameters were supplied.</returns>
    /// <exception cref="ArgumentException">Both a data file and rows were supplied, or rows were combined with the saved data.</exception>
    /// <exception cref="InvalidDataException">The rows do not match the report's fields.</exception>
    /// <exception cref="OfficeIMO.OfficeLimitExceededException">The rows exceed the row limit.</exception>
    public ReportData ReadData(ReportDocument report, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ValidateCore();
        return OfficeReportInput.Read(report, this, cancellationToken);
    }

    /// <summary>Creates an independent copy of these settings without checking them. The rows and parameter values are shared, not copied.</summary>
    public OfficeReportExportOptions Clone() => new() {
        DataPath = DataPath, Data = Data, Parameters = Parameters, Crystal = Crystal.Clone(), Culture = Culture is { IsReadOnly: false } ? (System.Globalization.CultureInfo)Culture.Clone() : Culture, DatasetName = DatasetName,
        ExcelLayout = ExcelLayout, HtmlLayout = HtmlLayout, UseUntrustedLimits = UseUntrustedLimits, OpenDataFile = OpenDataFile
    };

    IOfficeConversionRouteOptions IOfficeConversionRouteOptions.Clone() => Clone();

    /// <inheritdoc />
    /// <exception cref="ArgumentException">The settings combine a data file with rows, rows with the saved data, or name an undefined layout.</exception>
    public IOfficeConversionRouteOptions Snapshot() {
        ValidateCore();
        return Clone();
    }

    private void ValidateCore() {
        if (!Enum.IsDefined(typeof(ReportExcelLayout), ExcelLayout)) throw new ArgumentOutOfRangeException(nameof(ExcelLayout));
        if (!Enum.IsDefined(typeof(ReportHtmlLayout), HtmlLayout)) throw new ArgumentOutOfRangeException(nameof(HtmlLayout));
        if (DataPath != null && Data != null) throw new ArgumentException("Use either a data file or rows, not both.");
        if (Crystal.UseSavedData && (DataPath != null || Data != null))
            throw new ArgumentException("Use either the saved data or your own rows, not both.");
    }
}

/// <summary>Culture selection for <see cref="OfficeReportExportOptions"/>.</summary>
public static class OfficeReportExportOptionsExtensions {
    /// <summary>Sets the culture or restores the inherited default when null.</summary>
    public static OfficeReportExportOptions Culture(this OfficeReportExportOptions options, CultureInfo? value) {
        ArgumentNullException.ThrowIfNull(options);
        options.Culture = value;
        return options;
    }
}
