using OfficeIMO.Csv;
using OfficeIMO.Excel;

namespace OfficeIMO.Excel.Csv;

/// <summary>
/// Settings for moving rows between CSV and worksheets, in either direction. CSV parsing and writing stay with
/// <see cref="CsvReaderOptions"/> and <see cref="CsvSaveOptions"/>; these settings place the rows in the workbook.
/// </summary>
public sealed class ExcelCsvOptions {
    /// <summary>
    /// Gets or sets how CSV is parsed and typed. Defaults to a detected delimiter and inferred column types. A file
    /// import without options reads a <c>.tsv</c> or <c>.tab</c> file as IANA TSV, where quotes are data.
    /// </summary>
    public CsvReaderOptions CsvReader { get; set; } = CreateCsvReader();

    /// <summary>Gets or sets how CSV is written: delimiter, quoting, encoding and line breaks. Defaults to the CSV defaults.</summary>
    public CsvSaveOptions? CsvSave { get; set; }

    /// <summary>Gets or sets how worksheet cells are read for CSV: value projection and culture.</summary>
    public ExcelReaderOptions? ExcelReader { get; set; }

    /// <summary>Gets or sets the options for the workbook that <c>ToExcel</c> and <c>SaveAsExcel</c> create.</summary>
    public ExcelCreateOptions? ExcelCreate { get; set; }

    /// <summary>Gets or sets how <c>SaveAsExcel</c> writes the workbook, including its file format.</summary>
    public ExcelSaveOptions? ExcelSave { get; set; }

    /// <summary>Gets or sets the worksheet a CSV import adds to a workbook. Defaults to <c>Import</c>.</summary>
    public string SheetName { get; set; } = "Import";

    /// <summary>Gets or sets the A1 range written as CSV, or <see langword="null"/> (the default) for the used range.</summary>
    public string? Range { get; set; }

    /// <summary>
    /// Gets or sets whether the worksheet's first row holds the field names: written above imported rows, and read
    /// as names when a worksheet is written as CSV. Defaults to <see langword="true"/>.
    /// </summary>
    public bool HeaderRow { get; set; } = true;

    /// <summary>Gets or sets the 1-based row an import starts at. Defaults to 1.</summary>
    public int StartRow { get; set; } = 1;

    /// <summary>Gets or sets the 1-based column an import starts at. Defaults to 1.</summary>
    public int StartColumn { get; set; } = 1;

    /// <summary>Gets or sets whether an import creates an Excel table over its rows. Defaults to <see langword="true"/>.</summary>
    public bool CreateTable { get; set; } = true;

    /// <summary>Gets or sets the table name; when empty, the worksheet name is used.</summary>
    public string? TableName { get; set; }

    /// <summary>Gets or sets the table style. Defaults to <see cref="ExcelTableStyle.TableStyleMedium2"/>.</summary>
    public ExcelTableStyle TableStyle { get; set; } = ExcelTableStyle.TableStyleMedium2;

    /// <summary>Gets or sets whether the table has filter buttons. Defaults to <see langword="true"/>.</summary>
    public bool IncludeAutoFilter { get; set; } = true;

    /// <summary>Gets or sets whether imported columns are sized to their content.</summary>
    public bool AutoFit { get; set; }

    /// <summary>
    /// Gets or sets whether a conversion (<c>ToExcel</c>, <c>SaveAsExcel</c>, <c>ToCsv</c>, <c>SaveAsCsv</c>) reports loss
    /// or fails before writing. Imports into an existing workbook only report it.
    /// </summary>
    public OfficeLossPolicy LossPolicy { get; set; }

    /// <summary>
    /// Gets or sets a callback that receives the report of <c>ToExcel</c> and <c>ToCsv</c>: once for each call, also when
    /// nothing was lost, and before a refused loss throws. Saves and imports return their report instead.
    /// </summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    internal static CsvReaderOptions CreateCsvReader() => new CsvReaderOptions { DetectDelimiter = true, InferSchema = true };
}
