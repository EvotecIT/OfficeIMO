using System.Data.Common;
using OfficeIMO.Core.Internal;
using OfficeIMO.Csv;
using OfficeIMO.Excel;

namespace OfficeIMO.Excel.Csv;

/// <summary>Imports CSV into workbooks and converts CSV documents to workbooks, through the OfficeIMO.Csv reader.</summary>
public static class ExcelDocumentCsvExtensions {
    /// <summary>Imports a loaded CSV document into a new worksheet named <see cref="CsvExcelExportOptions.SheetName"/>.</summary>
    /// <param name="document">The workbook that receives the worksheet.</param>
    /// <param name="csv">The CSV document; <see cref="CsvExcelExportOptions.CsvLoad"/> sets its schema projection.</param>
    /// <param name="options">Where and how the rows are written, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    /// <returns>Where the rows went, the delimiter that was read and what the worksheet does not keep.</returns>
    public static ExcelCsvReport ImportCsv(this ExcelDocument document, CsvDocument csv, CsvExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(csv);
        cancellationToken.ThrowIfCancellationRequested();
        CsvExcelExportOptions resolved = CsvExcelExportOptions.CreateEffective(options);
        using DbDataReader reader = csv.CreateDataReader(resolved.CsvLoad, cancellationToken);
        return ExcelSheetCsvExtensions.Import(AddSheet(document, resolved), reader, resolved, cancellationToken, csv);
    }

    /// <summary>
    /// Reads a CSV file into a new worksheet. Without <paramref name="options"/>, a <c>.tsv</c> or <c>.tab</c> file is
    /// read as IANA TSV. To import CSV text, parse it with <see cref="CsvDocument.Parse(string, CsvLoadOptions?, CancellationToken)"/>.
    /// </summary>
    /// <param name="document">The workbook that receives the worksheet.</param>
    /// <param name="path">The CSV file.</param>
    /// <param name="options">How the CSV is parsed and where the rows are written, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    /// <returns>Where the rows went, the delimiter that was read and what the worksheet does not keep.</returns>
    public static ExcelCsvReport ImportCsv(this ExcelDocument document, string path, CsvExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        CsvExcelExportOptions resolved = CsvExcelExportOptions.CreateEffective(options, path);
        using DbDataReader reader = CsvDocument.OpenReader(path, resolved.CsvLoad, cancellationToken);
        return ExcelSheetCsvExtensions.Import(AddSheet(document, resolved), reader, resolved, cancellationToken);
    }

    /// <summary>Reads CSV from a stream, left open, into a new worksheet.</summary>
    /// <param name="document">The workbook that receives the worksheet.</param>
    /// <param name="stream">The CSV, read from its current position.</param>
    /// <param name="options">How the CSV is parsed and where the rows are written, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    /// <returns>Where the rows went, the delimiter that was read and what the worksheet does not keep.</returns>
    public static ExcelCsvReport ImportCsv(this ExcelDocument document, Stream stream, CsvExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        CsvExcelExportOptions resolved = CsvExcelExportOptions.CreateEffective(options);
        using DbDataReader reader = CsvDocument.OpenReader(stream, resolved.CsvLoad, cancellationToken);
        return ExcelSheetCsvExtensions.Import(AddSheet(document, resolved), reader, resolved, cancellationToken);
    }

    /// <summary>Reads a CSV file into a new worksheet on a worker thread.</summary>
    /// <inheritdoc cref="ImportCsv(ExcelDocument, string, CsvExcelExportOptions?, CancellationToken)"/>
    public static Task<ExcelCsvReport> ImportCsvAsync(this ExcelDocument document, string path, CsvExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Task.Run(() => document.ImportCsv(path, options, cancellationToken), cancellationToken);

    /// <summary>Reads CSV from a stream into a new worksheet on a worker thread.</summary>
    /// <inheritdoc cref="ImportCsv(ExcelDocument, Stream, CsvExcelExportOptions?, CancellationToken)"/>
    public static Task<ExcelCsvReport> ImportCsvAsync(this ExcelDocument document, Stream stream, CsvExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Task.Run(() => document.ImportCsv(stream, options, cancellationToken), cancellationToken);

    /// <summary>
    /// Converts CSV into a new workbook owned by the caller. <see cref="OfficeOutputOptions.OnReport"/> receives an
    /// <see cref="ExcelCsvReport"/> with what the workbook doesn't keep.
    /// </summary>
    public static ExcelDocument ToExcel(this CsvDocument csv, CsvExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options?.OnReport, (out OfficeConversionReport report) => {
            ExcelDocument workbook = csv.ToExcel(options, out ExcelCsvReport imported, cancellationToken);
            report = imported;
            return workbook;
        });

    /// <summary>Converts CSV into a new workbook and reports what the workbook does not keep.</summary>
    /// <exception cref="OfficeConversionException"><see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/> and the report describes loss.</exception>
    internal static ExcelDocument ToExcel(this CsvDocument csv, CsvExcelExportOptions? options, out ExcelCsvReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(csv);
        cancellationToken.ThrowIfCancellationRequested();
        CsvExcelExportOptions resolved = CsvExcelExportOptions.CreateEffective(options);
        ExcelDocument document = ExcelDocument.Create();
        try {
            report = document.ImportCsv(csv, resolved, cancellationToken);
            if (resolved.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return document;
        } catch {
            document.Dispose();
            throw;
        }
    }

    /// <summary>Converts CSV into a new workbook on a worker thread and returns it with its report.</summary>
    public static Task<OfficeConversionResult<ExcelDocument>> ToExcelAsync(this CsvDocument csv,
        CsvExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeConversionOutput.RunAsync(() => (csv.ToExcel(options, out ExcelCsvReport report, cancellationToken), (OfficeConversionReport)report), cancellationToken);

    /// <summary>Writes CSV as a workbook file, in the format the path extension names.</summary>
    public static OfficeConversionReport SaveAsExcel(this CsvDocument csv, string path,
        CsvExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        ExcelDocument.RequireDestination(path);
        CsvExcelExportOptions effective = CsvExcelExportOptions.CreateEffective(options);
        using ExcelDocument document = csv.ToExcel(effective, out ExcelCsvReport imported, cancellationToken);
        OfficeConversionReport report = imported;
        byte[] bytes = OfficeConversionOutput.Encode<ExcelSaveOptions>(ref report, effective, save => document.EncodeForPath(path, save));
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes CSV as an XLSX workbook to a stream, left open.</summary>
    public static OfficeConversionReport SaveAsExcel(this CsvDocument csv, Stream stream,
        CsvExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        CsvExcelExportOptions effective = CsvExcelExportOptions.CreateEffective(options);
        using ExcelDocument document = csv.ToExcel(effective, out ExcelCsvReport imported, cancellationToken);
        OfficeConversionReport report = imported;
        byte[] bytes = OfficeConversionOutput.Encode<ExcelSaveOptions>(ref report, effective, save => document.ToBytes(save, cancellationToken));
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Writes CSV as a workbook file asynchronously, in the format the path extension names.</summary>
    /// <remarks>The conversion runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this CsvDocument csv, string path,
        CsvExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        ExcelDocument.RequireDestination(path);
        CsvExcelExportOptions effective = CsvExcelExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using ExcelDocument document = csv.ToExcel(effective, out ExcelCsvReport imported, cancellationToken);
            OfficeConversionReport converted = imported;
            return (OfficeConversionOutput.Encode<ExcelSaveOptions>(ref converted, effective, save => document.EncodeForPath(path, save)), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes CSV as an XLSX workbook to a stream asynchronously.</summary>
    /// <remarks>The conversion runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this CsvDocument csv, Stream stream,
        CsvExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        CsvExcelExportOptions effective = CsvExcelExportOptions.CreateEffective(options);
        var (bytes, report) = await Task.Run(() => {
            using ExcelDocument document = csv.ToExcel(effective, out ExcelCsvReport imported, cancellationToken);
            OfficeConversionReport converted = imported;
            return (OfficeConversionOutput.Encode<ExcelSaveOptions>(ref converted, effective, save => document.ToBytes(save, cancellationToken)), converted);
        }, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken).ConfigureAwait(false);
    }

    private static ExcelSheet AddSheet(ExcelDocument document, CsvExcelExportOptions options) {
        if (string.IsNullOrWhiteSpace(options.SheetName)) throw new ArgumentException("SheetName cannot be empty.", nameof(options));
        return document.AddSheet(options.SheetName.Trim());
    }
}
