using OfficeIMO.Csv;
using OfficeIMO.Excel;

namespace OfficeIMO.Excel.Csv;

/// <summary>
/// Settings for putting CSV rows into a workbook: <c>ToExcel</c>, <c>ToExcelAsync</c>, <c>SaveAsExcel</c> and
/// <c>SaveAsExcelAsync</c> on a CSV document, and <c>ImportCsv</c> and <c>ImportCsvAsync</c> on a workbook or worksheet.
/// CSV parsing stays with <see cref="CsvLoad"/>; these settings place the rows in the workbook.
/// </summary>
/// <remarks>
/// <c>SaveAsExcel</c> picks the workbook format from the path extension and writes XLSX to a stream; to choose the
/// format, a password or a template, create the workbook yourself and call <c>ImportCsv</c>.
/// <see cref="OfficeOutputOptions.FileConflict"/> and <see cref="OfficeOutputOptions.MaxOutputBytes"/> apply to
/// <c>SaveAsExcel</c>. Values are parsed with <see cref="CsvLoadOptions.Culture"/>, so
/// <see cref="OfficeOutputOptions.Culture"/> must stay null, and the import reports no progress, so
/// <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed partial class CsvExcelExportOptions : OfficeOutputOptions {
    private CsvLoadOptions _csvLoad = CreateCsvLoad();

    /// <summary>
    /// Gets or sets how CSV is parsed and typed. Defaults to a detected delimiter and inferred column types. A file
    /// import without options reads a <c>.tsv</c> or <c>.tab</c> file as IANA TSV, where quotes are data.
    /// </summary>
    public CsvLoadOptions CsvLoad {
        get => _csvLoad;
        set => _csvLoad = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Gets or sets the worksheet that <c>ToExcel</c>, <c>SaveAsExcel</c> and a workbook's <c>ImportCsv</c> add.
    /// Defaults to <c>Import</c>. A worksheet's <c>ImportCsv</c> writes into that worksheet and ignores it.
    /// </summary>
    public string SheetName { get; set; } = "Import";

    /// <summary>Gets or sets whether the CSV field names are written above the rows. Defaults to <see langword="true"/>.</summary>
    public bool IncludeHeaderRow { get; set; } = true;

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

    /// <summary>Creates an independent copy, including the nested CSV load options.</summary>
    public CsvExcelExportOptions Clone() => (CsvExcelExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (CsvExcelExportOptions)MemberwiseClone();
        copy._csvLoad = _csvLoad.Clone();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("CSV to Excel");
        if (Progress != null) throw new ArgumentException("CSV to Excel reports no progress, so Progress must stay null.", nameof(Progress));
        if (StartRow < 1) throw new ArgumentOutOfRangeException(nameof(StartRow), "StartRow must be at least 1.");
        if (StartColumn < 1) throw new ArgumentOutOfRangeException(nameof(StartColumn), "StartColumn must be at least 1.");
        if (!Enum.IsDefined(typeof(ExcelTableStyle), TableStyle)) throw new ArgumentOutOfRangeException(nameof(TableStyle));
    }

    /// <summary>The validated copy an entry point works on. Without caller options a <c>.tsv</c> or <c>.tab</c> path is read as IANA TSV: quotes are data.</summary>
    internal static CsvExcelExportOptions CreateEffective(CsvExcelExportOptions? options, string? path = null) {
        CsvExcelExportOptions effective = options?.Clone() ?? new CsvExcelExportOptions();
        if (options is null && path != null && CsvProfiles.IsTabSeparatedPath(path)) {
            CsvLoadOptions tsv = CsvProfiles.CreateLoadOptions(CsvProfile.Tsv);
            tsv.InferSchema = true;
            effective.CsvLoad = tsv;
        }
        effective.Validate();
        return effective;
    }

    private static CsvLoadOptions CreateCsvLoad() => new CsvLoadOptions { DetectDelimiter = true, InferSchema = true };
}
