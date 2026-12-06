namespace OfficeIMO.Excel.Csv;

/// <summary>
/// The report of CSV rows imported into a worksheet: where they went, the delimiter that was read, and what the
/// worksheet does not keep. <see cref="OfficeConversionReport.ItemsWritten"/> is the number of data rows.
/// </summary>
public sealed class ExcelCsvReport : OfficeConversionReport {
    internal ExcelCsvReport(string sheetName, string? tableName, string range, string delimiterText, long rows,
        IEnumerable<OfficeDiagnostic> diagnostics)
        : base("CSV", "Excel", itemsWritten: rows, diagnostics: diagnostics) {
        SheetName = sheetName;
        TableName = tableName;
        Range = range;
        DelimiterText = delimiterText;
    }

    /// <summary>Gets the worksheet holding the imported rows.</summary>
    public string SheetName { get; }

    /// <summary>Gets the Excel table name, when a table was created.</summary>
    public string? TableName { get; }

    /// <summary>Gets the A1 range the rows occupy, or an empty string when nothing was written.</summary>
    public string Range { get; }

    /// <summary>Gets the delimiter the CSV was read with, including a detected one.</summary>
    public string DelimiterText { get; }
}
