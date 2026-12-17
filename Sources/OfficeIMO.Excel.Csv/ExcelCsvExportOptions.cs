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
[PowerForge.Fluent.Fluent]
public sealed partial class ExcelCsvExportOptions : OfficeOutputOptions {
    private CsvSaveOptions? _csvSave;
    private bool _explicitCsvSave;
    private ExcelReaderOptions _excelReader = new ExcelReaderOptions();

    /// <summary>
    /// Gets or sets how CSV is written. A <c>.tsv</c> or <c>.tab</c> path uses IANA TSV unless you assign
    /// a complete options object or configure a delimiter or quoting. Reading this property leaves the dialect unchanged.
    /// </summary>
    public CsvSaveOptions CsvSave {
        get => _csvSave ??= new CsvSaveOptions();
        set {
            _csvSave = value ?? throw new ArgumentNullException(nameof(value));
            _explicitCsvSave = true;
        }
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
    public bool HasHeaderRow { get; set; } = true;

    /// <summary>Creates an independent copy, including the nested CSV and reader options.</summary>
    public ExcelCsvExportOptions Clone() => (ExcelCsvExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ExcelCsvExportOptions {
            _csvSave = _csvSave?.Clone(),
            _explicitCsvSave = _explicitCsvSave,
            _excelReader = _excelReader.Clone(),
            Range = Range,
            HasHeaderRow = HasHeaderRow
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("Worksheet CSV reports no progress, so Progress must stay null.", nameof(Progress));
        if (Range != null && string.IsNullOrWhiteSpace(Range)) throw new ArgumentException("Range cannot be empty.", nameof(Range));
        if (_csvSave is { } csv) {
            if (csv.LossPolicy != OfficeLossPolicy.Fail || csv.FileConflict != OfficeFileConflictPolicy.Replace || csv.OnReport != null) {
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
        // Merely reading the editable child must not change the path's default dialect.
        if (!_explicitCsvSave && _csvSave != null && path != null && CsvProfiles.IsTabSeparatedPath(path)
            && save.Delimiter == null && save.DelimiterText == null && !save.HasExplicitQuoteMode
            && save.QuoteFields.Count == 0 && save.EscapeCharacter == null && save.QuoteCharacter == '"') {
            CsvSaveOptions tsv = CsvProfiles.CreateSaveOptions(CsvProfile.Tsv);
            save.Delimiter = tsv.Delimiter;
            save.QuoteMode = tsv.QuoteMode;
            save.Encoding ??= tsv.Encoding;
            if (!save.HasExplicitNewLine) save.NewLine = tsv.NewLine;
        }
        save.IncludeHeaderRow = HasHeaderRow && save.IncludeHeaderRow;
        save.LossPolicy = LossPolicy;
        save.FileConflict = FileConflict;
        save.MaxOutputBytes = Math.Min(save.MaxOutputBytes, MaxOutputBytes);
        save.Culture ??= Culture;
        return save;
    }
}
