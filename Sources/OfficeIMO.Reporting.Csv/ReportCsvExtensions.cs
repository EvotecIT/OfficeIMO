using System.Diagnostics;
using System.Data;
using System.Text;
using OfficeIMO.Csv;

namespace OfficeIMO.Reporting.Csv;

/// <summary>Writes prepared report data through the OfficeIMO CSV engine.</summary>
public static class ReportCsvExtensions {
    /// <summary>Writes the named dataset to a caller-owned CSV stream and leaves the stream open.</summary>
    /// <remarks>
    /// Uses strict UTF-8 without a BOM, CRLF records, invariant values, round-trip dates and empty fields for nulls.
    /// Text that a spreadsheet could run as a formula is prefixed with an apostrophe; numeric values are written unchanged.
    /// </remarks>
    public static OfficeConversionReport SaveAsCsv(this ReportResult report, string datasetName, Stream destination,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destination);
        var dataset = GetPreparedDataset(report, datasetName, cancellationToken);
        var timer = Stopwatch.StartNew();
        Write(dataset, destination, cancellationToken);
        return new OfficeConversionReport("Prepared report", "CSV", null, dataset.Rows.Count, timer.Elapsed);
    }

    /// <summary>Writes the named dataset to a CSV file and replaces an existing destination only after a successful export.</summary>
    public static OfficeConversionReport SaveAsCsv(this ReportResult report, string datasetName, string path,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        var dataset = GetPreparedDataset(report, datasetName, cancellationToken);
        string destination = Path.GetFullPath(path);
        var timer = Stopwatch.StartNew();
        report.WriteFile(destination, ReportOutputs.Csv, stream => Write(dataset, stream, cancellationToken), cancellationToken);
        return new OfficeConversionReport("Prepared report", "CSV", destination, dataset.Rows.Count, timer.Elapsed);
    }

    private static DataTable GetPreparedDataset(ReportResult report, string datasetName, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(report);
        report.Require(ReportOutputs.Csv);
        token.ThrowIfCancellationRequested();
        return report.GetDataset(datasetName);
    }

    private static void Write(DataTable dataset, Stream destination, CancellationToken token) {
        using var rows = dataset.CreateDataReader();
        using var writer = CsvRowWriter.CreateStream(destination, new CsvSaveOptions {
            Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true),
            NewLine = "\r\n",
            DateTimeFormat = "O",
            FormulaInjectionPolicy = CsvFormulaInjectionPolicy.Escape
        }, leaveOpen: true);
        writer.WriteDataReader(rows, token);
    }
}
