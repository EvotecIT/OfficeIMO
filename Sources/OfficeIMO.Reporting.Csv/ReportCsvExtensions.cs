using System.Text;
using OfficeIMO.Csv;

namespace OfficeIMO.Reporting.Csv;

/// <summary>Saves report datasets as CSV.</summary>
public static class ReportCsvExtensions {
    /// <summary>Saves the report dataset as CSV.</summary>
    /// <param name="report">The loaded report.</param>
    /// <param name="path">The file to write. An existing file stays untouched when the export fails.</param>
    /// <param name="data">The rows and parameter values, or null to use the ones attached by <see cref="ReportDocument.WithData"/> or saved in the report.</param>
    /// <param name="options">Output settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>What was written and every difference from the report's layout.</returns>
    /// <remarks>
    /// The file is UTF-8 without a byte order mark. Numbers and dates use a neutral format, and nulls are empty fields.
    /// Text that a spreadsheet could run as a formula gets a leading apostrophe.
    /// </remarks>
    public static OfficeConversionReport SaveAsCsv(this ReportDocument report, string path, ReportData? data = null,
        ReportCsvExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportCsvExportOptions.CreateEffective(options);
        return ReportExporter.Save(report, path, data, effective, ReportOutputs.Csv, "CSV",
            (result, output, token) => Write(result, effective.DatasetName ?? report.OnlyDataset(), output, token), cancellationToken);
    }

    /// <summary>Writes the report dataset as CSV to a stream and leaves the stream open.</summary>
    /// <remarks>
    /// The file is UTF-8 without a byte order mark. Numbers and dates use a neutral format, and nulls are empty fields.
    /// Text that a spreadsheet could run as a formula gets a leading apostrophe.
    /// </remarks>
    public static OfficeConversionReport SaveAsCsv(this ReportDocument report, Stream destination, ReportData? data = null,
        ReportCsvExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportCsvExportOptions.CreateEffective(options);
        return ReportExporter.Save(report, destination, data, effective, ReportOutputs.Csv, "CSV",
            (result, output, token) => Write(result, effective.DatasetName ?? report.OnlyDataset(), output, token), cancellationToken);
    }

    /// <summary>Asynchronously saves the report dataset as CSV.</summary>
    public static Task<OfficeConversionReport> SaveAsCsvAsync(this ReportDocument report, string path, ReportData? data = null,
        ReportCsvExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportCsvExportOptions.CreateEffective(options);
        return ReportExporter.SaveAsync(report, path, data, effective, ReportOutputs.Csv, "CSV",
            (result, output, token) => Write(result, effective.DatasetName ?? report.OnlyDataset(), output, token), cancellationToken);
    }

    /// <summary>Asynchronously writes the report dataset as CSV to a stream and leaves the stream open.</summary>
    public static Task<OfficeConversionReport> SaveAsCsvAsync(this ReportDocument report, Stream destination, ReportData? data = null,
        ReportCsvExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportCsvExportOptions.CreateEffective(options);
        return ReportExporter.SaveAsync(report, destination, data, effective, ReportOutputs.Csv, "CSV",
            (result, output, token) => Write(result, effective.DatasetName ?? report.OnlyDataset(), output, token), cancellationToken);
    }

    internal static ReportWritten Write(ReportResult report, string datasetName, Stream destination, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        var dataset = report.GetDataset(datasetName);
        using var rows = dataset.CreateDataReader();
        using var writer = CsvRowWriter.CreateStream(destination, new CsvSaveOptions {
            Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true),
            NewLine = "\r\n",
            DateTimeFormat = "O",
            FormulaInjectionPolicy = CsvFormulaInjectionPolicy.Escape
        }, leaveOpen: true);
        writer.WriteDataReader(rows, token);
        return new ReportWritten(dataset.Rows.Count);
    }
}
