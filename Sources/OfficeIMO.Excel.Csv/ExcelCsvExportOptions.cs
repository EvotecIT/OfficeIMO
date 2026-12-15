using OfficeIMO.Csv;
using OfficeIMO.Excel;

namespace OfficeIMO.Excel.Csv;

/// <summary>
/// Settings for writing worksheet values as CSV with <c>ToCsv</c>, <c>ToCsvAsync</c>, <c>SaveAsCsv</c> and
/// <c>SaveAsCsvAsync</c>. These settings choose the cells; <see cref="CsvSave"/> sets the CSV format.
/// </summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/>, <see cref="OfficeOutputOptions.FileConflict"/> and
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> apply to the CSV that is written, so leave them at their defaults on
/// <see cref="CsvSave"/>. CSV keeps cell values only, so <see cref="OfficeLossPolicy.Fail"/> refuses every worksheet.
/// <see cref="OfficeOutputOptions.Culture"/> formats the values when <see cref="CsvSave"/> sets no culture. Worksheet CSV
/// reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
public sealed class ExcelCsvExportOptions : OfficeOutputOptions {
    private CsvSaveOptions? _csvSave;
    private ExcelReaderOptions _excelReader = new ExcelReaderOptions();

    /// <summary>
    /// Gets or sets how CSV is written: delimiter, quoting, encoding and line breaks. Until it is set or read, a
    /// <c>.tsv</c> or <c>.tab</c> path is written as IANA TSV and everything else with the CSV defaults.
    /// </summary>
    public CsvSaveOptions CsvSave {
        get => _csvSave ??= new CsvSaveOptions();
        set => _csvSave = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Gets or sets how worksheet cells are read for CSV: value projection and culture.</summary>
    public ExcelReaderOptions ExcelReader {
        get => _excelReader;
        set => _excelReader = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Gets or sets the A1 range written as CSV, or <see langword="null"/> (the default) for the used range.</summary>
    public string? Range { get; set; }

    /// <summary>
    /// Gets or sets whether the first row of the range holds the field names. Defaults to <see langword="true"/>.
    /// When <see langword="false"/>, every row is data and the CSV has no header.
    /// </summary>
    public bool HeaderRow { get; set; } = true;

    /// <summary>Creates an independent copy, including the nested CSV and reader options.</summary>
    public ExcelCsvExportOptions Clone() => (ExcelCsvExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ExcelCsvExportOptions {
            _csvSave = _csvSave?.Clone(),
            _excelReader = _excelReader.Clone(),
            Range = Range,
            HeaderRow = HeaderRow
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("Worksheet CSV reports no progress, so Progress must stay null.", nameof(Progress));
        if (Range != null && string.IsNullOrWhiteSpace(Range)) throw new ArgumentException("Range cannot be empty.", nameof(Range));
        if (_csvSave is { } csv) {
            if (csv.LossPolicy != OfficeLossPolicy.Report || csv.FileConflict != OfficeFileConflictPolicy.Replace || csv.OnReport != null) {
                throw new ArgumentException("Set LossPolicy, FileConflict and OnReport on ExcelCsvExportOptions, not on CsvSave.", nameof(CsvSave));
            }
            csv.Validate();
        }
    }

    /// <summary>The validated copy an entry point works on.</summary>
    internal static ExcelCsvExportOptions CreateEffective(ExcelCsvExportOptions? options) {
        ExcelCsvExportOptions effective = options?.Clone() ?? new ExcelCsvExportOptions();
        effective.Validate();
        return effective;
    }

    /// <summary>The CSV writer settings for one save: the format from <see cref="CsvSave"/>, the output settings from these options.</summary>
    internal CsvSaveOptions CreateCsvSave(string? path) {
        CsvSaveOptions save = _csvSave?.Clone() ?? (path is null ? new CsvSaveOptions() : CsvProfiles.CreateDefaultSaveOptions(path));
        save.IncludeHeader = HeaderRow && save.IncludeHeader;
        save.LossPolicy = LossPolicy;
        save.FileConflict = FileConflict;
        save.MaxOutputBytes = Math.Min(save.MaxOutputBytes, MaxOutputBytes);
        save.Culture ??= Culture;
        return save;
    }
}
