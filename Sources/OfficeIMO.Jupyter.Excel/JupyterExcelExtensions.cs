using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Csv;
using OfficeIMO.Excel;

namespace OfficeIMO.Jupyter.Excel;

/// <summary>Exports a selected saved structured notebook output as tabular data.</summary>
public static class JupyterExcelExtensions {
    /// <summary>Saves the table as a CSV file, escaping formula-like text by default.</summary>
    /// <param name="output">Saved structured notebook output.</param>
    /// <param name="path">Destination file path.</param>
    /// <param name="options">CSV writing options, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>The report, naming the written file.</returns>
    public static OfficeConversionReport SaveAsCsv(this JupyterOutput output, string path,
        CsvSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(
            options?.FileConflict ?? OfficeFileConflictPolicy.Replace, nameof(options), fullPath);
        OfficeConversionReport? report = null;
        OfficeFileCommit.Write(fullPath, stream => report = output.SaveAsCsv(stream, options, cancellationToken), cancellationToken, conflict);
        return OfficeConversionOutput.WithPath(report!, fullPath);
    }

    /// <summary>Saves the table as CSV to a caller-owned stream, escaping formula-like text by default.</summary>
    /// <param name="output">Saved structured notebook output.</param>
    /// <param name="stream">Writable destination stream, left open.</param>
    /// <param name="options">CSV writing options, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>The report.</returns>
    public static OfficeConversionReport SaveAsCsv(this JupyterOutput output, Stream stream,
        CsvSaveOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        JupyterTable table = JupyterTable.Read(output, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (options?.ConfiguredFormulaInjectionPolicy == null) {
            options = options?.Clone() ?? new CsvSaveOptions();
            options.FormulaInjectionPolicy = CsvFormulaInjectionPolicy.Escape;
        }
        using (CsvRowWriter csv = CsvRowWriter.CreateStream(stream, options, leaveOpen: true)) {
            csv.WriteRows(table.Headers, ReadCsvRows(table, cancellationToken));
        }
        return new OfficeConversionReport("Jupyter Notebook output", "CSV", itemsWritten: table.RowCount, elapsed: timer.Elapsed);
    }

    /// <summary>Saves the table as a one-sheet XLSX file through the Excel streaming writer.</summary>
    /// <param name="output">Saved structured notebook output.</param>
    /// <param name="path">Destination file path.</param>
    /// <param name="options">Save options, or null for the defaults. <see cref="OfficeOutputOptions.FileConflict"/> applies;
    /// <see cref="ExcelSaveOptions.Format"/> must be <see cref="ExcelFileFormat.Xlsx"/>.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>The report, naming the written file.</returns>
    public static OfficeConversionReport SaveAsExcel(this JupyterOutput output, string path,
        ExcelSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        EnsureXlsx(options);
        string fullPath = Path.GetFullPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(
            options?.FileConflict ?? OfficeFileConflictPolicy.Replace, nameof(options), fullPath);
        OfficeConversionReport? report = null;
        OfficeFileCommit.Write(fullPath, stream => report = output.SaveAsExcel(stream, options, cancellationToken), cancellationToken, conflict);
        return OfficeConversionOutput.WithPath(report!, fullPath);
    }

    /// <summary>Saves a one-sheet XLSX to a caller-owned stream through the Excel streaming writer.</summary>
    /// <param name="output">Saved structured notebook output.</param>
    /// <param name="stream">Writable destination stream, left open.</param>
    /// <param name="options">Save options, or null for the defaults. <see cref="ExcelSaveOptions.Format"/> must be
    /// <see cref="ExcelFileFormat.Xlsx"/>.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>The report.</returns>
    public static OfficeConversionReport SaveAsExcel(this JupyterOutput output, Stream stream,
        ExcelSaveOptions? options = null, CancellationToken cancellationToken = default) {
        EnsureXlsx(options);
        var timer = Stopwatch.StartNew();
        JupyterTable table = JupyterTable.Read(output, cancellationToken);
        using (ExcelWorkbookWriter workbook = ExcelDocument.CreateWriter(stream, leaveOpen: true)) {
            workbook.WriteTable("Notebook data", table.Rows.EnumerateArray(), table.Headers, (writer, row) => {
                foreach (object? value in table.ReadRow(row, excel: true)) {
                    if (value == null) writer.WriteBlank();
                    else writer.Write(value);
                }
            }, cancellationToken);
        }
        return new OfficeConversionReport("Jupyter Notebook output", "XLSX", itemsWritten: table.RowCount, elapsed: timer.Elapsed);
    }

    private static void EnsureXlsx(ExcelSaveOptions? options) {
        if (options != null && options.Format != ExcelFileFormat.Xlsx) {
            throw new ArgumentException("Notebook tables are written as XLSX; set Format to Xlsx or leave it at its default.", nameof(options));
        }
    }

    private static IEnumerable<object?[]> ReadCsvRows(JupyterTable table, CancellationToken token) {
        foreach (var row in table.Rows.EnumerateArray()) {
            token.ThrowIfCancellationRequested();
            yield return table.ReadRow(row, excel: false);
        }
    }
}
