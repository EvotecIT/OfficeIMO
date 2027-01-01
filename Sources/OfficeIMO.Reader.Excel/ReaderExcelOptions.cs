using System.Globalization;
using OfficeIMO.Excel;

namespace OfficeIMO.Reader.Excel;

/// <summary>Controls Excel workbook projection into Reader chunks.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderExcelOptions {
    private bool? _hasHeaderRow;

    /// <summary>Optional worksheet name. When both selectors are omitted, use the selection in <see cref="ReadOptions"/> or read all worksheets.</summary>
    public string? SheetName { get; set; }

    /// <summary>Optional one-based worksheet position. Cannot be combined with SheetName.</summary>
    public int? SheetNumber { get; set; }

    /// <summary>Optional A1 range applied to each selected worksheet. Defaults to the range in <see cref="ReadOptions"/> or the used range.</summary>
    public string? A1Range { get; set; }

    /// <summary>Treats the first range row as column names. Defaults to <see cref="ExcelReaderOptions.HasHeaderRow"/> or true.</summary>
    public bool HasHeaderRow {
        get => _hasHeaderRow ?? ReadOptions?.HasHeaderRow ?? true;
        set => _hasHeaderRow = value;
    }

    /// <summary>Number of source rows requested per extraction chunk.</summary>
    public int ChunkRows { get; set; } = 200;

    /// <summary>
    /// Maximum cell positions projected into table rows across the workbook. Defaults to 5,000,000. Long stretches of blank
    /// rows and columns are left out and do not count. A worksheet that needs more than is left is cut to its first rows with a
    /// warning, and later worksheets keep their share. A worksheet without room for a single row below its header is not read and
    /// reported with a warning, or with an <see cref="OfficeLimitExceededException"/> when no worksheet could be read. The
    /// workbook tables of the worksheets that were read whole are listed again under their names and may together take as many
    /// positions.
    /// </summary>
    public long MaxProjectedCells { get; set; } = 5_000_000;

    /// <summary>Optional low-level Excel read policy.</summary>
    public ExcelReaderOptions? ReadOptions { get; set; }

    /// <summary>
    /// Chooses whether cell text is the value as each cell's number format displays it, such as <c>3.20%</c>,
    /// <c>$31,200.00</c> or <c>2024-01-15</c>, or the stored value. Defaults to <see cref="ReaderExcelCellText.Formatted"/>.
    /// </summary>
    public ReaderExcelCellText CellText { get; set; } = ReaderExcelCellText.Formatted;

    /// <summary>
    /// Culture used to display formatted cell text. Defaults to <see cref="CultureInfo.InvariantCulture"/>, so the same
    /// workbook produces the same text on every machine; workbooks do not record the locale they were edited in.
    /// Literal currency symbols and locale tags inside a number format are kept as written.
    /// </summary>
    public CultureInfo CellTextCulture { get; set; } = CultureInfo.InvariantCulture;

    /// <summary>
    /// Import options for the legacy spreadsheet handler (Lotus 1-2-3, Quattro Pro, Multiplan, Works, SYLK and DIF).
    /// Used only by <see cref="OfficeDocumentReaderBuilderExcelExtensions.AddLegacySpreadsheetHandler"/>.
    /// </summary>
    public global::OfficeIMO.Excel.Legacy.SpreadsheetImportOptions? LegacyImport { get; set; }
}

/// <summary>Selects how Excel cell values become extracted text.</summary>
public enum ReaderExcelCellText {
    /// <summary>
    /// Text as the cell's number format displays it: percentages, currency, dates, times, fractions and scientific
    /// notation follow the format, General numbers use up to 15 significant digits, and booleans read TRUE or FALSE.
    /// </summary>
    Formatted = 0,

    /// <summary>
    /// Stored values: numbers as invariant text, date-formatted cells as ISO 8601 timestamps and
    /// booleans as True or False.
    /// </summary>
    Raw = 1
}
