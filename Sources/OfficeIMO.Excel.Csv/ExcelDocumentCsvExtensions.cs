using System.Data.Common;
using OfficeIMO.Core.Internal;
using OfficeIMO.Csv;
using OfficeIMO.Excel;

namespace OfficeIMO.Excel.Csv;

/// <summary>Imports CSV into workbooks and converts CSV documents to workbooks, through the OfficeIMO.Csv reader.</summary>
public static class ExcelDocumentCsvExtensions {
    /// <summary>Imports a loaded CSV document into a new worksheet named <see cref="ExcelCsvOptions.SheetName"/>.</summary>
    public static ExcelCsvReport ImportCsv(this ExcelDocument document, CsvDocument csv, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(csv);
        cancellationToken.ThrowIfCancellationRequested();
        ExcelCsvOptions resolved = Resolve(options);
        using DbDataReader reader = csv.CreateDataReader(resolved.CsvReader, cancellationToken);
        return ExcelSheetCsvExtensions.Import(AddSheet(document, resolved), reader, resolved, cancellationToken);
    }

    /// <summary>
    /// Reads a CSV file into a new worksheet. Without <paramref name="options"/>, a <c>.tsv</c> or <c>.tab</c> file is
    /// read as IANA TSV.
    /// </summary>
    public static ExcelCsvReport ImportCsvFile(this ExcelDocument document, string path, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ExcelCsvOptions resolved = Resolve(options, path);
        using DbDataReader reader = CsvDocument.OpenReader(path, resolved.CsvReader, cancellationToken: cancellationToken);
        return ExcelSheetCsvExtensions.Import(AddSheet(document, resolved), reader, resolved, cancellationToken);
    }

    /// <summary>Reads CSV from a stream, left open, into a new worksheet.</summary>
    public static ExcelCsvReport ImportCsv(this ExcelDocument document, Stream stream, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ExcelCsvOptions resolved = Resolve(options);
        using DbDataReader reader = CsvDocument.OpenReader(stream, resolved.CsvReader, cancellationToken: cancellationToken);
        return ExcelSheetCsvExtensions.Import(AddSheet(document, resolved), reader, resolved, cancellationToken);
    }

    /// <summary>
    /// Parses CSV text into a new worksheet. The text is already decoded, so <see cref="CsvReaderOptions.Encoding"/>
    /// does not apply.
    /// </summary>
    public static ExcelCsvReport ImportCsvText(this ExcelDocument document, string text, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(text);
        ExcelCsvOptions resolved = Resolve(options);
        using DbDataReader reader = CsvDocument.OpenReader(new StringReader(text), resolved.CsvReader, cancellationToken: cancellationToken);
        return ExcelSheetCsvExtensions.Import(AddSheet(document, resolved), reader, resolved, cancellationToken);
    }

    /// <summary>Reads a CSV file into a new worksheet on a worker thread.</summary>
    /// <inheritdoc cref="ImportCsvFile(ExcelDocument, string, ExcelCsvOptions?, CancellationToken)"/>
    public static Task<ExcelCsvReport> ImportCsvFileAsync(this ExcelDocument document, string path, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Task.Run(() => document.ImportCsvFile(path, options, cancellationToken), cancellationToken);

    /// <summary>Reads CSV from a stream into a new worksheet on a worker thread.</summary>
    /// <inheritdoc cref="ImportCsv(ExcelDocument, Stream, ExcelCsvOptions?, CancellationToken)"/>
    public static Task<ExcelCsvReport> ImportCsvAsync(this ExcelDocument document, Stream stream, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Task.Run(() => document.ImportCsv(stream, options, cancellationToken), cancellationToken);

    /// <summary>
    /// Converts CSV into a new workbook owned by the caller. <see cref="ExcelCsvOptions.OnReport"/> receives an
    /// <see cref="ExcelCsvReport"/> with what the workbook doesn't keep.
    /// </summary>
    public static ExcelDocument ToExcel(this CsvDocument csv, ExcelCsvOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options?.OnReport, (out OfficeConversionReport report) => {
            ExcelDocument workbook = csv.ToExcel(options, out ExcelCsvReport imported, cancellationToken);
            report = imported;
            return workbook;
        });

    /// <summary>Converts CSV into a new workbook and reports what the workbook does not keep.</summary>
    /// <exception cref="OfficeConversionException"><see cref="ExcelCsvOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/> and the report describes loss.</exception>
    internal static ExcelDocument ToExcel(this CsvDocument csv, ExcelCsvOptions? options, out ExcelCsvReport report,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(csv);
        cancellationToken.ThrowIfCancellationRequested();
        ExcelCsvOptions resolved = Resolve(options);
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
        ExcelCsvOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeConversionOutput.RunAsync(() => (csv.ToExcel(options, out ExcelCsvReport report, cancellationToken), (OfficeConversionReport)report), cancellationToken);

    /// <summary>Writes CSV as a workbook file, in the format <see cref="ExcelCsvOptions.ExcelSave"/> selects.</summary>
    public static OfficeConversionReport SaveAsExcel(this CsvDocument csv, string path,
        ExcelCsvOptions? options = null, CancellationToken cancellationToken = default) {
        ExcelDocument.RequireDestination(path);
        using ExcelDocument document = csv.ToExcel(options, out ExcelCsvReport report, cancellationToken);
        OfficeConversionFailures.Run(report, () => document.SaveAsync(path, options?.ExcelSave, cancellationToken).GetAwaiter().GetResult());
        return OfficeConversionOutput.WithPath(report, Path.GetFullPath(path));
    }

    /// <summary>Writes CSV as a workbook to a stream, left open.</summary>
    public static OfficeConversionReport SaveAsExcel(this CsvDocument csv, Stream stream,
        ExcelCsvOptions? options = null, CancellationToken cancellationToken = default) {
        using ExcelDocument document = csv.ToExcel(options, out ExcelCsvReport report, cancellationToken);
        OfficeConversionFailures.Run(report, () => document.SaveAsync(stream, options?.ExcelSave, cancellationToken).GetAwaiter().GetResult());
        return report;
    }

    /// <summary>Writes CSV as a workbook file asynchronously.</summary>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this CsvDocument csv, string path,
        ExcelCsvOptions? options = null, CancellationToken cancellationToken = default) {
        ExcelDocument.RequireDestination(path);
        using ExcelDocument document = csv.ToExcel(options, out ExcelCsvReport report, cancellationToken);
        await OfficeConversionFailures.RunAsync(report, () => document.SaveAsync(path, options?.ExcelSave, cancellationToken)).ConfigureAwait(false);
        return OfficeConversionOutput.WithPath(report, Path.GetFullPath(path));
    }

    /// <summary>Writes CSV as a workbook to a stream asynchronously.</summary>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this CsvDocument csv, Stream stream,
        ExcelCsvOptions? options = null, CancellationToken cancellationToken = default) {
        using ExcelDocument document = csv.ToExcel(options, out ExcelCsvReport report, cancellationToken);
        await OfficeConversionFailures.RunAsync(report, () => document.SaveAsync(stream, options?.ExcelSave, cancellationToken)).ConfigureAwait(false);
        return report;
    }

    private static ExcelSheet AddSheet(ExcelDocument document, ExcelCsvOptions options) {
        if (string.IsNullOrWhiteSpace(options.SheetName)) throw new ArgumentException("SheetName cannot be empty.", nameof(options));
        return document.AddSheet(options.SheetName.Trim());
    }

    // Without caller options a .tsv or .tab file is read as IANA TSV: quotes are data.
    internal static ExcelCsvOptions Resolve(ExcelCsvOptions? options, string path) {
        if (options is null && CsvProfiles.IsTabSeparatedPath(path)) {
            CsvReaderOptions tsv = CsvProfiles.CreateReaderOptions(CsvProfile.Tsv);
            tsv.InferSchema = true;
            options = new ExcelCsvOptions { CsvReader = tsv };
        }

        return Resolve(options);
    }

    internal static ExcelCsvOptions Resolve(ExcelCsvOptions? options) {
        ExcelCsvOptions resolved = options ?? new ExcelCsvOptions();
        if (resolved.CsvReader == null) throw new ArgumentException("CsvReader cannot be null.", nameof(options));
        if (resolved.StartRow < 1) throw new ArgumentOutOfRangeException(nameof(options), "StartRow must be at least 1.");
        if (resolved.StartColumn < 1) throw new ArgumentOutOfRangeException(nameof(options), "StartColumn must be at least 1.");
        if (resolved.Range != null && string.IsNullOrWhiteSpace(resolved.Range)) throw new ArgumentException("Range cannot be empty.", nameof(options));
        return resolved;
    }
}
