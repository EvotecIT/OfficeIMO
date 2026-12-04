using System.Data;
using OfficeIMO.Excel;

namespace OfficeIMO.Reporting.Excel;

/// <summary>Projects prepared report datasets into an Excel workbook.</summary>
public static class ReportExcelExtensions {
    /// <summary>Writes the prepared workbook to a file and replaces an existing destination only after a successful export.</summary>
    public static void SaveAsTabularXlsx(this ReportResult report, string path, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        report.WriteFile(path, ReportOutputs.TabularXlsx, stream => report.SaveAsTabularXlsx(stream, cancellationToken), cancellationToken);
    }

    /// <summary>Writes one worksheet per prepared dataset to a caller-owned stream.</summary>
    public static void SaveAsTabularXlsx(this ReportResult report, Stream destination,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        report.Require(ReportOutputs.TabularXlsx);
        cancellationToken.ThrowIfCancellationRequested();

        foreach (DataTable table in report.Tables) {
            ValidateNumericCells(table, cancellationToken);
        }

        using var workbook = ExcelDocument.CreateWriter(destination,
            new ExcelWriterOptions { CreateTable = true, SaveOptions = new ExcelSaveOptions() }, leaveOpen: true);
        try {
            foreach (DataTable table in report.Tables) {
                workbook.WriteTable(table.TableName, table, cancellationToken);
            }
        } catch {
            workbook.Abort();
            throw;
        }
    }

    private static void ValidateNumericCells(DataTable table, CancellationToken cancellationToken) {
        foreach (DataRow row in table.Rows) {
            cancellationToken.ThrowIfCancellationRequested();
            for (int column = 0; column < table.Columns.Count; column++) {
                object value = row[column];
                if (CoerceValueHelper.TryGetWideNumberText(value, out _)
                    || value is double d && (double.IsInfinity(d) || double.IsNaN(d))
                    || value is float f && (float.IsInfinity(f) || float.IsNaN(f))) {
                    throw new ReportException("REPORT_XLSX_NUMBER", $"{table.TableName}.{table.Columns[column].ColumnName}",
                        "The value cannot be emitted as an Excel numeric cell without changing its type or precision.");
                }
            }
        }
    }
}
