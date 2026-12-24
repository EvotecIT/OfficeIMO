using System.Data;
using System.Data.Common;
using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Csv;
using OfficeIMO.Excel;

namespace OfficeIMO.Excel.Csv;

/// <summary>Imports CSV into worksheets and writes worksheets as CSV, through the OfficeIMO.Csv reader and writer.</summary>
public static class ExcelSheetCsvExtensions {
    /// <summary>Imports a loaded CSV document into this worksheet.</summary>
    /// <param name="sheet">The worksheet that receives the rows.</param>
    /// <param name="csv">The CSV document; <see cref="CsvExcelExportOptions.CsvLoad"/> sets its schema projection.</param>
    /// <param name="options">Where and how the rows are written, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    /// <returns>Where the rows went, the delimiter that was read and what the worksheet does not keep.</returns>
    public static ExcelCsvReport ImportCsv(this ExcelSheet sheet, CsvDocument csv, CsvExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentNullException.ThrowIfNull(csv);
        cancellationToken.ThrowIfCancellationRequested();
        CsvExcelExportOptions resolved = CsvExcelExportOptions.CreateEffective(options);
        using DbDataReader reader = csv.CreateDataReader(resolved.CsvLoad, cancellationToken);
        return Import(sheet, reader, resolved, cancellationToken, csv);
    }

    /// <summary>
    /// Reads a CSV file into this worksheet. Without <paramref name="options"/>, a <c>.tsv</c> or <c>.tab</c> file is
    /// read as IANA TSV. To import CSV text, parse it with <see cref="CsvDocument.Parse(string, CsvLoadOptions?, CancellationToken)"/>.
    /// </summary>
    /// <param name="sheet">The worksheet that receives the rows.</param>
    /// <param name="path">The CSV file.</param>
    /// <param name="options">How the CSV is parsed and where the rows are written, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    /// <returns>Where the rows went, the delimiter that was read and what the worksheet does not keep.</returns>
    public static ExcelCsvReport ImportCsv(this ExcelSheet sheet, string path, CsvExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        CsvExcelExportOptions resolved = CsvExcelExportOptions.CreateEffective(options, path);
        using DbDataReader reader = CsvDocument.OpenReader(path, resolved.CsvLoad, cancellationToken);
        return Import(sheet, reader, resolved, cancellationToken);
    }

    /// <summary>Reads CSV from a stream, left open, into this worksheet.</summary>
    /// <param name="sheet">The worksheet that receives the rows.</param>
    /// <param name="stream">The CSV, read from its current position.</param>
    /// <param name="options">How the CSV is parsed and where the rows are written, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    /// <returns>Where the rows went, the delimiter that was read and what the worksheet does not keep.</returns>
    public static ExcelCsvReport ImportCsv(this ExcelSheet sheet, Stream stream, CsvExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        CsvExcelExportOptions resolved = CsvExcelExportOptions.CreateEffective(options);
        using DbDataReader reader = CsvDocument.OpenReader(stream, resolved.CsvLoad, cancellationToken);
        return Import(sheet, reader, resolved, cancellationToken);
    }

    /// <summary>Reads a CSV file into this worksheet on a worker thread.</summary>
    /// <inheritdoc cref="ImportCsv(ExcelSheet, string, CsvExcelExportOptions?, CancellationToken)"/>
    public static Task<ExcelCsvReport> ImportCsvAsync(this ExcelSheet sheet, string path, CsvExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Task.Run(() => sheet.ImportCsv(path, options, cancellationToken), cancellationToken);

    /// <summary>Reads CSV from a stream into this worksheet on a worker thread.</summary>
    /// <inheritdoc cref="ImportCsv(ExcelSheet, Stream, CsvExcelExportOptions?, CancellationToken)"/>
    public static Task<ExcelCsvReport> ImportCsvAsync(this ExcelSheet sheet, Stream stream, CsvExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Task.Run(() => sheet.ImportCsv(stream, options, cancellationToken), cancellationToken);

    /// <summary>Reads the worksheet's values (or <see cref="ExcelCsvExportOptions.Range"/>) into a CSV document.</summary>
    public static CsvDocument ToCsv(this ExcelSheet sheet, ExcelCsvExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options?.OnReport, (out OfficeConversionReport report) => sheet.ToCsv(options, out report, cancellationToken));

    /// <summary>Reads the worksheet's values into a CSV document and reports what CSV does not keep.</summary>
    /// <exception cref="OfficeConversionException"><see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>.</exception>
    internal static CsvDocument ToCsv(this ExcelSheet sheet, ExcelCsvExportOptions? options, out OfficeConversionReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        ExcelCsvExportOptions resolved = ExcelCsvExportOptions.CreateEffective(options);
        report = ExportReport(sheet, resolved);
        return OfficeInvalidFile.Convert(OfficeLimitOwners.Excel, () => ReadValues(sheet, resolved, cancellationToken));
    }

    private static CsvDocument ReadValues(ExcelSheet sheet, ExcelCsvExportOptions resolved, CancellationToken cancellationToken) {
        using ExcelWorkbookDataReader reader = OpenSheet(sheet, resolved, cancellationToken);
        var document = CsvDocument.Create();
        if (reader.FieldCount == 0) return document;

        var headers = new string[reader.FieldCount];
        for (int index = 0; index < headers.Length; index++) headers[index] = reader.GetName(index);
        document.Headers(headers);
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
        ExcelCsvExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeConversionOutput.RunAsync(() => (sheet.ToCsv(options, out OfficeConversionReport report, cancellationToken), report), cancellationToken);

    /// <summary>Streams the worksheet's values to a CSV file without building a CSV document.</summary>
    /// <exception cref="OfficeConversionException"><see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>.</exception>
    public static OfficeConversionReport SaveAsCsv(this ExcelSheet sheet, string path, ExcelCsvExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        ExcelCsvExportOptions resolved = ExcelCsvExportOptions.CreateEffective(options);
        OfficeConversionReport report = ExportReport(sheet, resolved);
        return OfficeInvalidFile.Convert(OfficeLimitOwners.Excel, () => {
            using ExcelWorkbookDataReader reader = OpenSheet(sheet, resolved, cancellationToken);
            CsvSaveOptions save = resolved.CreateCsvSave(path);
            // A worksheet without cells has no fields and becomes an empty file.
            bool empty = reader.FieldCount == 0;
            OfficeConversionReport written = report;
            OfficeConversionFailures.Run(report, () => written = empty
                ? CsvDocument.Create().Save(path, save, cancellationToken)
                : CsvDocument.WriteDataReader(path, reader, save, cancellationToken));
            return OfficeConversionOutput.WithPath(report.WithAddedDiagnostics(written.Diagnostics), Path.GetFullPath(path));
        });
    }

    /// <summary>Streams the worksheet's values as CSV to a stream, left open.</summary>
    /// <exception cref="OfficeConversionException"><see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/>.</exception>
    public static OfficeConversionReport SaveAsCsv(this ExcelSheet sheet, Stream stream, ExcelCsvExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        ExcelCsvExportOptions resolved = ExcelCsvExportOptions.CreateEffective(options);
        OfficeConversionReport report = ExportReport(sheet, resolved);
        return OfficeInvalidFile.Convert(OfficeLimitOwners.Excel, () => {
            using ExcelWorkbookDataReader reader = OpenSheet(sheet, resolved, cancellationToken);
            CsvSaveOptions save = resolved.CreateCsvSave(null);
            // A worksheet without cells has no fields and becomes an empty file.
            bool empty = reader.FieldCount == 0;
            OfficeConversionReport written = report;
            OfficeConversionFailures.Run(report, () => written = empty
                ? CsvDocument.Create().Save(stream, save, cancellationToken)
                : CsvDocument.WriteDataReader(stream, reader, save, leaveOpen: true, cancellationToken: cancellationToken));
            return report.WithAddedDiagnostics(written.Diagnostics);
        });
    }

    /// <summary>Streams the worksheet's values to a CSV file on a worker thread.</summary>
    public static Task<OfficeConversionReport> SaveAsCsvAsync(this ExcelSheet sheet, string path, ExcelCsvExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Task.Run(() => sheet.SaveAsCsv(path, options, cancellationToken), cancellationToken);

    /// <summary>Streams the worksheet's values as CSV to a stream on a worker thread.</summary>
    public static Task<OfficeConversionReport> SaveAsCsvAsync(this ExcelSheet sheet, Stream stream, ExcelCsvExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Task.Run(() => sheet.SaveAsCsv(stream, options, cancellationToken), cancellationToken);

    private static OfficeConversionReport ExportReport(ExcelSheet sheet, ExcelCsvExportOptions options) {
        var report = new OfficeConversionReport("Excel", "CSV", diagnostics: new[] {
            new OfficeDiagnostic("EXCEL_CSV_VALUES_ONLY", OfficeDiagnosticSeverity.Warning,
                "CSV holds the selected cell values. Workbook formatting, formulas, drawings and other native features are not assessed for preservation.",
                sheet.Name, "Excel.Csv", OfficeConversionLossKind.Unassessed)
        });
        if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return report;
    }

    internal static ExcelCsvReport Import(ExcelSheet sheet, IDataReader reader, CsvExcelExportOptions options, CancellationToken cancellationToken, CsvDocument? source = null) {
        cancellationToken.ThrowIfCancellationRequested();
        string delimiterText = reader is CsvDataReader csvReader
            ? csvReader.DelimiterText
            : options.CsvLoad.DelimiterText ?? options.CsvLoad.Delimiter.ToString();
        var diagnostics = new List<OfficeDiagnostic>();
        if (!options.IncludeHeaderRow) diagnostics.Add(new OfficeDiagnostic(
            "CSV_EXCEL_HEADERS_OMITTED", OfficeDiagnosticSeverity.Warning, "CSV field names are not written to the workbook.",
            format: "Excel.Csv", lossKind: OfficeConversionLossKind.Omission));
        if (options.CsvLoad.InferSchema || options.CsvLoad.Schema != null) diagnostics.Add(new OfficeDiagnostic(
            "CSV_EXCEL_SCHEMA_PROJECTION", OfficeDiagnosticSeverity.Warning,
            "CSV values use the requested typed schema projection; preservation of their original lexical spelling is not assessed.",
            format: "Excel.Csv", lossKind: OfficeConversionLossKind.Unassessed));
        if (reader.FieldCount == 0) return new ExcelCsvReport(sheet.Name, null, string.Empty, delimiterText, 0, diagnostics);

        string tableName = string.IsNullOrWhiteSpace(options.TableName) ? sheet.Name : options.TableName!.Trim();
        ExcelDataReaderInsertResult imported = sheet.InsertDataReader(reader, options.StartRow, options.StartColumn,
            options.IncludeHeaderRow, tableName, options.TableStyle, options.IncludeAutoFilter, options.CreateTable, options.AutoFit,
            cancellationToken);
        // A materialized document already skipped these rows. A streaming document reports the current pass only.
        IReadOnlyList<CsvParseError>? errors = source?.InMemoryRows != null ? source.ParseErrors : (reader as CsvDataReader)?.ParseErrors;
        if (errors != null) {
            foreach (CsvParseError error in errors) {
                diagnostics.Add(new OfficeDiagnostic("CSV_EXCEL_RECORD_SKIPPED", OfficeDiagnosticSeverity.Warning,
                    "The malformed CSV record on line " + error.LineNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) + " was skipped: " + error.Message, format: "Excel.Csv", lossKind: OfficeConversionLossKind.Omission));
            }
        }

        return new ExcelCsvReport(imported.SheetName, imported.TableName, imported.Range, delimiterText, imported.RowCount, diagnostics);
    }

    private static ExcelWorkbookDataReader OpenSheet(ExcelSheet sheet, ExcelCsvExportOptions options, CancellationToken cancellationToken) {
        ExcelReaderOptions source = options.ExcelReader;
        var linked = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken, source.CancellationToken);
        try {
            ExcelReaderOptions effective = source.ForSheet(sheet.Name, options.Range, options.HasHeaderRow, linked.Token);
            // The reader formats number and date headers, so they need the culture the writer gives the values.
            if (effective.Culture.Equals(CultureInfo.InvariantCulture))
                effective.Culture = options.CsvSave.Culture ?? options.Culture ?? effective.Culture;
            return sheet.CreateDataReader(effective).OwnLifetime(linked);
        } catch {
            linked.Dispose();
            throw;
        }
    }
}
