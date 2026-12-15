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
        CsvExcelExportOptions resolved = Resolve(options);
        using DbDataReader reader = csv.CreateDataReader(resolved.CsvLoad, cancellationToken);
        return ExcelSheetCsvExtensions.Import(AddSheet(document, resolved), reader, resolved, cancellationToken);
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
        CsvExcelExportOptions resolved = Resolve(options, path);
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
        CsvExcelExportOptions resolved = Resolve(options);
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
    /// Converts CSV into a new workbook owned by the caller. <see cref="CsvExcelExportOptions.OnReport"/> receives an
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
    /// <exception cref="OfficeConversionException"><see cref="CsvExcelExportOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/> and the report describes loss.</exception>
    internal static ExcelDocument ToExcel(this CsvDocument csv, CsvExcelExportOptions? options, out ExcelCsvReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(csv);
        cancellationToken.ThrowIfCancellationRequested();
        CsvExcelExportOptions resolved = Resolve(options);
        ExcelDocument document = ExcelDocument.Create(resolved.ExcelCreate);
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

    /// <summary>Writes CSV as a workbook file, in the format <see cref="CsvExcelExportOptions.ExcelSave"/> selects.</summary>
    public static OfficeConversionReport SaveAsExcel(this CsvDocument csv, string path,
        CsvExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        ExcelDocument.RequireDestination(path);
        using ExcelDocument document = csv.ToExcel(options, out ExcelCsvReport report, cancellationToken);
        OfficeConversionFailures.Run(report, () => document.SaveAsync(path, options?.ExcelSave, cancellationToken).GetAwaiter().GetResult());
        return OfficeConversionOutput.WithPath(report, Path.GetFullPath(path));
    }

    /// <summary>Writes CSV as a workbook to a stream, left open.</summary>
    public static OfficeConversionReport SaveAsExcel(this CsvDocument csv, Stream stream,
        CsvExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        using ExcelDocument document = csv.ToExcel(options, out ExcelCsvReport report, cancellationToken);
        OfficeConversionFailures.Run(report, () => document.SaveAsync(stream, options?.ExcelSave, cancellationToken).GetAwaiter().GetResult());
        return report;
    }

    /// <summary>Writes CSV as a workbook file asynchronously.</summary>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this CsvDocument csv, string path,
        CsvExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        ExcelDocument.RequireDestination(path);
        using ExcelDocument document = csv.ToExcel(options, out ExcelCsvReport report, cancellationToken);
        await OfficeConversionFailures.RunAsync(report, () => document.SaveAsync(path, options?.ExcelSave, cancellationToken)).ConfigureAwait(false);
        return OfficeConversionOutput.WithPath(report, Path.GetFullPath(path));
    }

    /// <summary>Writes CSV as a workbook to a stream asynchronously.</summary>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this CsvDocument csv, Stream stream,
        CsvExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        using ExcelDocument document = csv.ToExcel(options, out ExcelCsvReport report, cancellationToken);
        await OfficeConversionFailures.RunAsync(report, () => document.SaveAsync(stream, options?.ExcelSave, cancellationToken)).ConfigureAwait(false);
        return report;
    }

    private static ExcelSheet AddSheet(ExcelDocument document, CsvExcelExportOptions options) {
        if (string.IsNullOrWhiteSpace(options.SheetName)) throw new ArgumentException("SheetName cannot be empty.", nameof(options));
        return document.AddSheet(options.SheetName.Trim());
    }

    // Without caller options a .tsv or .tab file is read as IANA TSV: quotes are data.
    internal static CsvExcelExportOptions Resolve(CsvExcelExportOptions? options, string path) {
        if (options is null && CsvProfiles.IsTabSeparatedPath(path)) {
            CsvLoadOptions tsv = CsvProfiles.CreateLoadOptions(CsvProfile.Tsv);
            tsv.InferSchema = true;
            options = new CsvExcelExportOptions { CsvLoad = tsv };
        }

        return Resolve(options);
    }

    internal static CsvExcelExportOptions Resolve(CsvExcelExportOptions? options) {
        CsvExcelExportOptions resolved = options ?? new CsvExcelExportOptions();
        if (resolved.CsvLoad == null) throw new ArgumentException("CsvLoad cannot be null.", nameof(options));
        if (resolved.StartRow < 1) throw new ArgumentOutOfRangeException(nameof(options), "StartRow must be at least 1.");
        if (resolved.StartColumn < 1) throw new ArgumentOutOfRangeException(nameof(options), "StartColumn must be at least 1.");
        return resolved;
    }

    internal static ExcelCsvExportOptions Resolve(ExcelCsvExportOptions? options) {
        ExcelCsvExportOptions resolved = options ?? new ExcelCsvExportOptions();
        if (resolved.Range != null && string.IsNullOrWhiteSpace(resolved.Range)) throw new ArgumentException("Range cannot be empty.", nameof(options));
        return resolved;
    }
}
