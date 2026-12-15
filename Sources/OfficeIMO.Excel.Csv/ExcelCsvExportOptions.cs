using OfficeIMO.Csv;
using OfficeIMO.Excel;

namespace OfficeIMO.Excel.Csv;

/// <summary>
/// Settings for writing worksheet values as CSV with <c>ToCsv</c>, <c>ToCsvAsync</c>, <c>SaveAsCsv</c> and
/// <c>SaveAsCsvAsync</c>. CSV writing stays with <see cref="CsvSaveOptions"/>; these settings choose the cells.
/// </summary>
public sealed class ExcelCsvExportOptions {
    /// <summary>Gets or sets how CSV is written: delimiter, quoting, encoding and line breaks. Defaults to the CSV defaults.</summary>
    public CsvSaveOptions? CsvSave { get; set; }

    /// <summary>Gets or sets how worksheet cells are read for CSV: value projection and culture.</summary>
    public ExcelReaderOptions? ExcelReader { get; set; }

    /// <summary>Gets or sets the A1 range written as CSV, or <see langword="null"/> (the default) for the used range.</summary>
    public string? Range { get; set; }

    /// <summary>
    /// Gets or sets whether the first row of the range holds the field names. Defaults to <see langword="true"/>.
    /// When <see langword="false"/>, every row is data and the CSV has no header.
    /// </summary>
    public bool HeaderRow { get; set; } = true;

    /// <summary>
    /// Gets or sets whether the conversion reports loss or fails before writing. CSV keeps cell values only, so
    /// <see cref="OfficeLossPolicy.Fail"/> refuses every worksheet.
    /// </summary>
    public OfficeLossPolicy LossPolicy { get; set; }

    /// <summary>
    /// Gets or sets a callback that receives the report of <c>ToCsv</c>: once for each call, also when nothing was
    /// lost, and before a refused loss throws. Saves return their report instead.
    /// </summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }
}
