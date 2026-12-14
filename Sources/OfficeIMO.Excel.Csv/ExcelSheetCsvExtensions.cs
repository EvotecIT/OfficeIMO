using System.Data;
using System.Data.Common;
using OfficeIMO.Core.Internal;
using OfficeIMO.Csv;
using OfficeIMO.Excel;

namespace OfficeIMO.Excel.Csv;

/// <summary>Imports CSV into worksheets and writes worksheets as CSV, through the OfficeIMO.Csv reader and writer.</summary>
public static class ExcelSheetCsvExtensions {
    /// <summary>Imports a loaded CSV document into this worksheet.</summary>
    public static ExcelCsvReport ImportCsv(this ExcelSheet sheet, CsvDocument csv, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentNullException.ThrowIfNull(csv);
        cancellationToken.ThrowIfCancellationRequested();
        ExcelCsvOptions resolved = ExcelDocumentCsvExtensions.Resolve(options);
        using DbDataReader reader = csv.CreateDataReader(resolved.CsvReader, cancellationToken);
        return Import(sheet, reader, resolved, cancellationToken);
    }

    /// <summary>
    /// Reads a CSV file into this worksheet. Without <paramref name="options"/>, a <c>.tsv</c> or <c>.tab</c> file is
    /// read as IANA TSV.
    /// </summary>
    public static ExcelCsvReport ImportCsvFile(this ExcelSheet sheet, string path, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ExcelCsvOptions resolved = ExcelDocumentCsvExtensions.Resolve(options, path);
        using DbDataReader reader = CsvDocument.OpenReader(path, resolved.CsvReader, cancellationToken: cancellationToken);
        return Import(sheet, reader, resolved, cancellationToken);
    }

    /// <summary>Reads CSV from a stream, left open, into this worksheet.</summary>
    public static ExcelCsvReport ImportCsv(this ExcelSheet sheet, Stream stream, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        ExcelCsvOptions resolved = ExcelDocumentCsvExtensions.Resolve(options);
        using DbDataReader reader = CsvDocument.OpenReader(stream, resolved.CsvReader, cancellationToken: cancellationToken);
        return Import(sheet, reader, resolved, cancellationToken);
    }

    /// <summary>
    /// Parses CSV text into this worksheet. The text is already decoded, so <see cref="CsvReaderOptions.Encoding"/>
    /// does not apply.
    /// </summary>
    public static ExcelCsvReport ImportCsvText(this ExcelSheet sheet, string text, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentNullException.ThrowIfNull(text);
        ExcelCsvOptions resolved = ExcelDocumentCsvExtensions.Resolve(options);
        using DbDataReader reader = CsvDocument.OpenReader(new StringReader(text), resolved.CsvReader, cancellationToken: cancellationToken);
        return Import(sheet, reader, resolved, cancellationToken);
    }

    /// <summary>Reads a CSV file into this worksheet on a worker thread.</summary>
    /// <inheritdoc cref="ImportCsvFile(ExcelSheet, string, ExcelCsvOptions?, CancellationToken)"/>
    public static Task<ExcelCsvReport> ImportCsvFileAsync(this ExcelSheet sheet, string path, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Task.Run(() => sheet.ImportCsvFile(path, options, cancellationToken), cancellationToken);

    /// <summary>Reads CSV from a stream into this worksheet on a worker thread.</summary>
    /// <inheritdoc cref="ImportCsv(ExcelSheet, Stream, ExcelCsvOptions?, CancellationToken)"/>
    public static Task<ExcelCsvReport> ImportCsvAsync(this ExcelSheet sheet, Stream stream, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Task.Run(() => sheet.ImportCsv(stream, options, cancellationToken), cancellationToken);

    /// <summary>Reads the worksheet's values (or <see cref="ExcelCsvOptions.Range"/>) into a CSV document.</summary>
    public static CsvDocument ToCsv(this ExcelSheet sheet, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options?.OnReport, (out OfficeConversionReport report) => sheet.ToCsv(options, out report, cancellationToken));

    /// <summary>Reads the worksheet's values into a CSV document and reports what CSV does not keep.</summary>
    /// <exception cref="OfficeConversionException"><see cref="ExcelCsvOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>.</exception>
    internal static CsvDocument ToCsv(this ExcelSheet sheet, ExcelCsvOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        ExcelCsvOptions resolved = ExcelDocumentCsvExtensions.Resolve(options);
        report = ExportReport(sheet, resolved);
        using ExcelWorkbookDataReader reader = OpenSheet(sheet, resolved, cancellationToken);
        var document = CsvDocument.Create();
        if (reader.FieldCount == 0) return document;

        var headers = new string[reader.FieldCount];
        for (int index = 0; index < headers.Length; index++) headers[index] = reader.GetName(index);
        document.Header(headers);
        var values = new object?[reader.FieldCount];
        while (reader.Read()) {
            cancellationToken.ThrowIfCancellationRequested();
            for (int index = 0; index < values.Length; index++) {
                object value = reader.GetValue(index);
                values[index] = ReferenceEquals(value, DBNull.Value) ? null : value;
            }
            document.AddRow((object?[])values.Clone());
        }
        return document;
    }

    /// <summary>Reads the worksheet's values into a CSV document on a worker thread and returns it with its report.</summary>
    public static Task<OfficeConversionResult<CsvDocument>> ToCsvAsync(this ExcelSheet sheet,
        ExcelCsvOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeConversionOutput.RunAsync(() => (sheet.ToCsv(options, out OfficeConversionReport report, cancellationToken), report), cancellationToken);

    /// <summary>Streams the worksheet's values to a CSV file without building a CSV document.</summary>
    /// <exception cref="OfficeConversionException"><see cref="ExcelCsvOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>.</exception>
    public static OfficeConversionReport SaveAsCsv(this ExcelSheet sheet, string path, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        ExcelCsvOptions resolved = ExcelDocumentCsvExtensions.Resolve(options);
        OfficeConversionReport report = ExportReport(sheet, resolved);
        using ExcelWorkbookDataReader reader = OpenSheet(sheet, resolved, cancellationToken);
        OfficeConversionReport written = report;
        OfficeConversionFailures.Run(report, () => written = CsvDocument.WriteDataReader(path, reader,
            SaveOptions(resolved.CsvSave ?? CsvProfiles.CreateDefaultSaveOptions(path), resolved.HeaderRow), cancellationToken));
        return OfficeConversionOutput.WithPath(report.WithAddedDiagnostics(written.Diagnostics), Path.GetFullPath(path));
    }

    /// <summary>Streams the worksheet's values as CSV to a stream, left open.</summary>
    /// <exception cref="OfficeConversionException"><see cref="ExcelCsvOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>.</exception>
    public static OfficeConversionReport SaveAsCsv(this ExcelSheet sheet, Stream stream, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        ExcelCsvOptions resolved = ExcelDocumentCsvExtensions.Resolve(options);
        OfficeConversionReport report = ExportReport(sheet, resolved);
        using ExcelWorkbookDataReader reader = OpenSheet(sheet, resolved, cancellationToken);
        OfficeConversionReport written = report;
        OfficeConversionFailures.Run(report, () => written = CsvDocument.WriteDataReader(stream, reader,
            SaveOptions(resolved.CsvSave, resolved.HeaderRow), leaveOpen: true, cancellationToken: cancellationToken));
        return report.WithAddedDiagnostics(written.Diagnostics);
    }

    /// <summary>Streams the worksheet's values to a CSV file on a worker thread.</summary>
    public static Task<OfficeConversionReport> SaveAsCsvAsync(this ExcelSheet sheet, string path, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Task.Run(() => sheet.SaveAsCsv(path, options, cancellationToken), cancellationToken);

    /// <summary>Streams the worksheet's values as CSV to a stream on a worker thread.</summary>
    public static Task<OfficeConversionReport> SaveAsCsvAsync(this ExcelSheet sheet, Stream stream, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Task.Run(() => sheet.SaveAsCsv(stream, options, cancellationToken), cancellationToken);

    private static OfficeConversionReport ExportReport(ExcelSheet sheet, ExcelCsvOptions options) {
        var report = new OfficeConversionReport("Excel", "CSV", diagnostics: new[] {
            new OfficeDiagnostic("EXCEL_CSV_VALUES_ONLY", OfficeDiagnosticSeverity.Warning,
                "CSV holds the selected cell values. Workbook formatting, formulas, drawings and other native features are not assessed for preservation.",
                sheet.Name, "Excel.Csv", OfficeConversionLossKind.Unassessed)
        });
        if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return report;
    }

    internal static ExcelCsvReport Import(ExcelSheet sheet, IDataReader reader, ExcelCsvOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string delimiterText = reader is CsvDataReader csvReader
            ? csvReader.DelimiterText
            : options.CsvReader.DelimiterText ?? options.CsvReader.Delimiter.ToString();
        var diagnostics = new List<OfficeDiagnostic>();
        if (!options.HeaderRow) diagnostics.Add(new OfficeDiagnostic(
            "CSV_EXCEL_HEADERS_OMITTED", OfficeDiagnosticSeverity.Warning, "CSV field names are not written to the workbook.",
            format: "Excel.Csv", lossKind: OfficeConversionLossKind.Omission));
        if (options.CsvReader.InferSchema || options.CsvReader.Schema != null) diagnostics.Add(new OfficeDiagnostic(
            "CSV_EXCEL_SCHEMA_PROJECTION", OfficeDiagnosticSeverity.Warning,
            "CSV values use the requested typed schema projection; preservation of their original lexical spelling is not assessed.",
            format: "Excel.Csv", lossKind: OfficeConversionLossKind.Unassessed));
        if (reader.FieldCount == 0) return new ExcelCsvReport(sheet.Name, null, string.Empty, delimiterText, 0, diagnostics);

        string tableName = string.IsNullOrWhiteSpace(options.TableName) ? sheet.Name : options.TableName!.Trim();
        ExcelDataReaderInsertResult imported = sheet.InsertDataReader(reader, options.StartRow, options.StartColumn,
            options.HeaderRow, tableName, options.TableStyle, options.IncludeAutoFilter, options.CreateTable, options.AutoFit,
            cancellationToken);
        // Records skipped with CsvParseErrorAction.SkipRow are rows the worksheet does not receive.
        if (reader is CsvDataReader { ParseErrors.Count: > 0 } parsed) {
            foreach (CsvParseError error in parsed.ParseErrors) {
                diagnostics.Add(new OfficeDiagnostic("CSV_EXCEL_RECORD_SKIPPED", OfficeDiagnosticSeverity.Warning,
                    "The malformed CSV record on line " + error.LineNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) + " was skipped: " + error.Message, format: "Excel.Csv", lossKind: OfficeConversionLossKind.Omission));
            }
        }

        return new ExcelCsvReport(imported.SheetName, imported.TableName, imported.Range, delimiterText, imported.RowCount, diagnostics);
    }

    private static ExcelWorkbookDataReader OpenSheet(ExcelSheet sheet, ExcelCsvOptions options, CancellationToken cancellationToken) {
        ExcelReaderOptions source = options.ExcelReader ?? new ExcelReaderOptions();
        var linked = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken, source.CancellationToken);
        try {
            ExcelReaderOptions effective = source.ForSheet(sheet.Name, options.Range, options.HeaderRow, linked.Token);
            return sheet.CreateDataReader(effective).OwnLifetime(linked);
        } catch {
            linked.Dispose();
            throw;
        }
    }

    private static CsvSaveOptions SaveOptions(CsvSaveOptions? options, bool headerRow) {
        CsvSaveOptions resolved = options?.Clone() ?? new CsvSaveOptions();
        resolved.IncludeHeader = headerRow && resolved.IncludeHeader;
        return resolved;
    }
}
