using OfficeIMO.Csv;
using OfficeIMO.Excel;

namespace OfficeIMO.Excel.Csv;

/// <summary>
/// Settings for putting CSV rows into a workbook: <c>ToExcel</c>, <c>ToExcelAsync</c>, <c>SaveAsExcel</c> and
/// <c>SaveAsExcelAsync</c> on a CSV document, and <c>ImportCsv</c> and <c>ImportCsvAsync</c> on a workbook or worksheet.
/// CSV parsing stays with <see cref="CsvLoadOptions"/>; these settings place the rows in the workbook.
/// </summary>
public sealed class CsvExcelExportOptions {
    /// <summary>
    /// Gets or sets how CSV is parsed and typed. Defaults to a detected delimiter and inferred column types. A file
    /// import without options reads a <c>.tsv</c> or <c>.tab</c> file as IANA TSV, where quotes are data.
    /// </summary>
    public CsvLoadOptions CsvLoad { get; set; } = CreateCsvLoad();

    /// <summary>
    /// Gets or sets the options for the workbook that <c>ToExcel</c> and <c>SaveAsExcel</c> create. Imports into an
    /// existing workbook ignore it.
    /// </summary>
    public ExcelCreateOptions? ExcelCreate { get; set; }

    /// <summary>
    /// Gets or sets how <c>SaveAsExcel</c> writes the workbook, including its file format. Other calls ignore it.
    /// </summary>
    public ExcelSaveOptions? ExcelSave { get; set; }

    /// <summary>
    /// Gets or sets the worksheet that <c>ToExcel</c>, <c>SaveAsExcel</c> and a workbook's <c>ImportCsv</c> add.
    /// Defaults to <c>Import</c>. A worksheet's <c>ImportCsv</c> writes into that worksheet and ignores it.
    /// </summary>
    public string SheetName { get; set; } = "Import";

    /// <summary>Gets or sets whether the CSV field names are written above the rows. Defaults to <see langword="true"/>.</summary>
    public bool HeaderRow { get; set; } = true;

    /// <summary>Gets or sets the 1-based row the rows start at. Defaults to 1.</summary>
    public int StartRow { get; set; } = 1;

    /// <summary>Gets or sets the 1-based column the rows start at. Defaults to 1.</summary>
    public int StartColumn { get; set; } = 1;

    /// <summary>Gets or sets whether an Excel table is created over the rows. Defaults to <see langword="true"/>.</summary>
    public bool CreateTable { get; set; } = true;

    /// <summary>Gets or sets the table name; when empty, the worksheet name is used.</summary>
    public string? TableName { get; set; }

    /// <summary>Gets or sets the table style. Defaults to <see cref="ExcelTableStyle.TableStyleMedium2"/>.</summary>
    public ExcelTableStyle TableStyle { get; set; } = ExcelTableStyle.TableStyleMedium2;

    /// <summary>Gets or sets whether the table has filter buttons. Defaults to <see langword="true"/>.</summary>
    public bool IncludeAutoFilter { get; set; } = true;

    /// <summary>Gets or sets whether the columns are sized to their content.</summary>
    public bool AutoFit { get; set; }

    /// <summary>
    /// Gets or sets whether <c>ToExcel</c> and <c>SaveAsExcel</c> report loss or fail before writing. Imports into an
    /// existing workbook only report it.
    /// </summary>
    public OfficeLossPolicy LossPolicy { get; set; }

    /// <summary>
    /// Gets or sets a callback that receives the report of <c>ToExcel</c>: once for each call, also when nothing was
    /// lost, and before a refused loss throws. Saves and imports return their report instead.
    /// </summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    internal static CsvLoadOptions CreateCsvLoad() => new CsvLoadOptions { DetectDelimiter = true, InferSchema = true };
}
