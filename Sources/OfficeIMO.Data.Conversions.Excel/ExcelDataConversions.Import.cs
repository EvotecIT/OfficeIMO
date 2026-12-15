using System.Data;
using System.Xml.Linq;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Csv;

namespace OfficeIMO.Data.Conversions;

public static partial class ExcelDataConversions {
    private const int MaxWorksheetRows = 1_048_576;
    private const int MaxWorksheetColumns = 16_384;
    private const int MaxCellTextLength = 32_767;

    /// <summary>
    /// Imports the rows of JSON, JSON Lines, YAML, TOML, XML, CSV or TSV data into an existing worksheet, starting at
    /// <paramref name="startRow"/> and <paramref name="startColumn"/>. The column names come from the data and are written
    /// as the first row. Text stays literal: a value such as <c>=SUM(A1)</c> is written as text, not as a formula.
    /// </summary>
    /// <remarks>
    /// The data is read and converted before the worksheet changes, so invalid input or a loss refused with
    /// <see cref="OfficeLossPolicy.Fail"/> leaves the worksheet as it was. Data holding several tables needs
    /// <see cref="DataConversionOptions.Select"/> to choose one.
    /// CSV and TSV whose types are inferred (the default) use the canonical inference of <see cref="DataConversionOptions.InferTypes"/>,
    /// so identifiers such as <c>007</c> stay text. With <see cref="DataConversionOptions.InferTypes"/> off, or a schema or schema
    /// inference set on <see cref="DataConversionOptions.CsvReader"/>, they go through
    /// <see cref="OfficeIMO.Excel.Csv.ExcelSheetCsvExtensions.ImportCsv(ExcelSheet, Stream, OfficeIMO.Excel.Csv.CsvExcelExportOptions?, CancellationToken)"/>:
    /// <see cref="DataConversionOptions.CsvReader"/> and <see cref="OfficeOutputOptions.Culture"/> set how the rows are parsed, rows are
    /// written as they are read, no table is created, and loss is reported rather than refused. A source read with
    /// <see cref="OfficeIMO.Csv.CsvLoadOptions.HasHeaderRow"/> off writes no header row. Call <c>ImportCsv</c> directly
    /// for the table, placement and typing settings of <see cref="OfficeIMO.Excel.Csv.CsvExcelExportOptions"/>.
    /// </remarks>
    /// <param name="sheet">The worksheet that receives the rows.</param>
    /// <param name="input">The data to read, from its current position; left open.</param>
    /// <param name="format">The format of <paramref name="input"/>. Workbook formats are not data inputs.</param>
    /// <param name="startRow">First destination row, one-based.</param>
    /// <param name="startColumn">First destination column, one-based.</param>
    /// <param name="options">Row selection, mapping and per-format settings, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    /// <returns>The rows written and what the worksheet could not hold.</returns>
    /// <exception cref="ArgumentException"><paramref name="format"/> is a workbook format.</exception>
    /// <exception cref="OfficeConversionException">
    /// The data holds several tables and none is selected, the rows do not fit in the worksheet, a value is longer than
    /// the 32,767 characters a cell holds, or
    /// the loss policy is <see cref="OfficeLossPolicy.Fail"/> and a value changes.
    /// </exception>
    public static OfficeConversionReport ImportData(this ExcelSheet sheet, Stream input, DataFormat format, int startRow = 1, int startColumn = 1,
        DataConversionOptions? options = null, CancellationToken cancellationToken = default) {
        if (sheet == null) throw new ArgumentNullException(nameof(sheet));
        if (input == null) throw new ArgumentNullException(nameof(input));
        if (DataFormats.IsWorkbook(format)) {
            throw new ArgumentException(DataFormats.Name(format) + " is a workbook, not data rows. Open it with ExcelDocument.Load and copy the cells instead.", nameof(format));
        }

        CheckStart(startRow, startColumn);
        bool headers = !(DataFormats.IsTable(format) && options?.CsvReader is { HasHeaderRow: false } && options.CsvReader.Header is null);
        if (DataFormats.IsTable(format) && (options?.InferTypes == false || options?.CsvReader is { Schema: not null } or { InferSchema: true })) {
            return ImportTable(sheet, input, format == DataFormat.Tsv, startRow, startColumn, headers, options, cancellationToken);
        }
        Stream? spooled = null;
        try {
            if (!input.CanSeek) input = spooled = DataConversionEngine.Spool(input, cancellationToken, format, options);
            using StructuredDataReader rows = StructuredDataReader.Create(input, format, options, owned: null, text: false, cancellationToken);
            return Import(sheet, rows, startRow, startColumn, headers, DataFormats.Name(format));
        } finally {
            spooled?.Dispose();
        }
    }

    /// <summary>
    /// Imports the rows of an XML document into an existing worksheet, such as the output of
    /// <see cref="ToXml(ExcelSheet, DataConversionOptions?, CancellationToken)"/>. Column names are written as the first row and text stays literal.
    /// </summary>
    /// <inheritdoc cref="ImportData(ExcelSheet, Stream, DataFormat, int, int, DataConversionOptions?, CancellationToken)"/>
    public static OfficeConversionReport ImportData(this ExcelSheet sheet, XDocument document, int startRow = 1, int startColumn = 1,
        DataConversionOptions? options = null, CancellationToken cancellationToken = default) {
        if (sheet == null) throw new ArgumentNullException(nameof(sheet));
        if (document == null) throw new ArgumentNullException(nameof(document));
        CheckStart(startRow, startColumn);
        var context = new DataConversionContext(options, cancellationToken);
        using var rows = new StructuredDataReader(XmlDataConversions.Open(document), 1, context, text: false, owned: null);
        return Import(sheet, rows, startRow, startColumn, headers: true, "XML");
    }

    private static void CheckStart(int startRow, int startColumn) {
        if (startRow < 1 || startRow > MaxWorksheetRows) throw new ArgumentOutOfRangeException(nameof(startRow));
        if (startColumn < 1 || startColumn > MaxWorksheetColumns) throw new ArgumentOutOfRangeException(nameof(startColumn));
    }

    // Literal or schema-typed CSV and TSV go through OfficeIMO.Excel.Csv. The defaults match DataConversion's CSV reading.
    // Inferred types stay with the canonical inference above, which keeps non-canonical numbers such as 007 as text.
    private static OfficeConversionReport ImportTable(ExcelSheet sheet, Stream input, bool tsv, int startRow, int startColumn, bool headers,
        DataConversionOptions? options, CancellationToken cancellationToken) {
        OfficeIMO.Csv.CsvLoadOptions load = options?.CsvReader?.Clone()
            ?? OfficeIMO.Csv.CsvProfiles.CreateLoadOptions(tsv ? OfficeIMO.Csv.CsvProfile.Tsv : OfficeIMO.Csv.CsvProfile.Strict);
        if (options?.Culture != null) load.Culture = options.Culture;
        if (load.Schema == null && options?.InferTypes == false) load.InferSchema = false;
        return sheet.ImportCsv(input, new OfficeIMO.Excel.Csv.CsvExcelExportOptions {
            CsvLoad = load,
            HeaderRow = headers,
            StartRow = startRow,
            StartColumn = startColumn,
            CreateTable = false
        }, cancellationToken);
    }

    // The rows are converted in full before the worksheet changes, so a failure or a refused loss leaves it untouched.
    private static OfficeConversionReport Import(ExcelSheet sheet, StructuredDataReader rows, int startRow, int startColumn, bool headers, string source) {
        DataConversionContext context = rows.Context;
        if (rows.TableCount > 1) {
            throw RequestInvalid("The data holds " + rows.TableCount.ToString(CultureInfo.InvariantCulture)
                + " tables; choose one with DataConversionOptions.Select.", "Excel", source);
        }

        if (rows.FieldCount == 0) return context.CreateReport(source, "Excel");

        // Bounds and cell text limits are checked while staging, before any cell is written.
        long maxRows = MaxWorksheetRows - (long)startRow + 1 - (headers ? 1 : 0);
        if ((long)startColumn + rows.FieldCount - 1 > MaxWorksheetColumns) throw DoesNotFit(startRow, startColumn, source);
        using var table = new DataTable { CaseSensitive = true, Locale = CultureInfo.InvariantCulture };
        for (int i = 0; i < rows.FieldCount; i++) {
            string name = rows.GetName(i);
            if (headers) CheckCellText(name, source);
            table.Columns.Add(name, typeof(object));
        }

        var cells = new ExcelValueReader(rows);
        var values = new object[rows.FieldCount];
        while (cells.Read()) {
            context.CancellationToken.ThrowIfCancellationRequested();
            if (table.Rows.Count >= maxRows) throw DoesNotFit(startRow, startColumn, source);
            cells.GetValues(values);
            foreach (object value in values) {
                if (value is string text) CheckCellText(text, source);
            }

            table.Rows.Add(values);
        }

        context.ThrowIfLossNotAllowed(source, "Excel");
        using (DataTableReader reader = table.CreateDataReader()) {
            sheet.InsertDataReader(reader, startRow, startColumn, headers, createTable: false, cancellationToken: context.CancellationToken);
        }

        return context.CreateReport(source, "Excel");
    }

    private static OfficeConversionException DoesNotFit(int startRow, int startColumn, string source) =>
        RequestInvalid("The data does not fit in the worksheet from row " + startRow.ToString(CultureInfo.InvariantCulture)
            + ", column " + startColumn.ToString(CultureInfo.InvariantCulture) + ".", "Excel", source);

    private static void CheckCellText(string text, string source) {
        if (text.Length > MaxCellTextLength) {
            throw RequestInvalid("A value of " + text.Length.ToString(CultureInfo.InvariantCulture)
                + " characters exceeds the " + MaxCellTextLength.ToString(CultureInfo.InvariantCulture) + " characters an Excel cell holds.", "Excel", source);
        }
    }
}
