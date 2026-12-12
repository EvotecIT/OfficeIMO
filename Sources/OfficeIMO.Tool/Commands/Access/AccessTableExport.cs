using System.Globalization;
using OfficeIMO.Access;
using OfficeIMO.Csv;
using OfficeIMO.Excel;

namespace OfficeIMO.Tool.Commands.Access;

internal sealed record AccessTableExportReport(
    int SchemaVersion,
    string SourceSha256,
    string Table,
    string Format,
    string OutputFile,
    long RowsWritten,
    string[] Notes);

internal static class AccessTableExport {
    internal static AccessTableExportReport Write(AccessDocument document, string tableName, string destination,
        long maximumRows, CancellationToken token) {
        AccessTable table = document.Tables[tableName];
        long count = table.RowCount;
        if (count > maximumRows) throw new InvalidDataException("The selected Access table exceeds --max-rows.");
        using AccessDataReader reader = table.OpenDataReader(token);
        string[] columns = new string[reader.FieldCount];
        for (int ordinal = 0; ordinal < columns.Length; ordinal++) {
            Type type = reader.GetFieldType(ordinal);
            if (type == typeof(AccessComplexValue) || type == typeof(AccessOpaqueValue) || type == typeof(byte[]))
                throw new NotSupportedException("Access table export requires scalar columns. Use attachment export for attachment fields.");
            columns[ordinal] = reader.GetName(ordinal);
        }

        bool csv = Path.GetExtension(destination).Equals(".csv", StringComparison.OrdinalIgnoreCase);
        try {
            if (csv) {
                CsvDocument.WriteDataReader(destination, reader, new CsvSaveOptions {
                    DateTimeFormat = "O",
                    FormulaInjectionPolicy = CsvFormulaInjectionPolicy.Escape,
                    FileConflict = OfficeFileConflictPolicy.Fail
                }, token);
            } else {
                using var workbook = ExcelDocument.CreateWriter(destination, new ExcelWriterOptions { NoClobber = true });
                workbook.WriteTable("Data", ReadRows(reader), columns, WriteExcelRow, token);
            }
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            throw new AccessCliOutputException("Unable to publish the Access table export. Choose a new writable destination.", exception);
        }

        string[] notes = csv
            ? ["CSV renders null and empty text as blank fields. Formula-like text is escaped with a leading apostrophe."]
            : ["Dates outside Excel's display range or millisecond precision are written as ISO text. Integers and decimals wider than 15 significant digits are written as text."];
        return new AccessTableExportReport(1, document.Inspection!.Sha256, table.Name, csv ? "csv" : "xlsx",
            Path.GetFileName(destination), count, notes);
    }

    private static IEnumerable<AccessDataReader> ReadRows(AccessDataReader reader) {
        while (reader.Read()) yield return reader;
    }

    private static void WriteExcelRow(ExcelDocument.ExcelTabularRowWriter writer, AccessDataReader reader) {
        for (int ordinal = 0; ordinal < reader.FieldCount; ordinal++) {
            if (reader.IsDBNull(ordinal)) {
                writer.WriteBlank();
                continue;
            }

            object value = reader.GetValue(ordinal);
            if (value is DateTime date && (date < new DateTime(1900, 1, 1) || date.Ticks % TimeSpan.TicksPerMillisecond != 0)) {
                writer.Write(date.ToString("O", CultureInfo.InvariantCulture));
            } else {
                writer.Write(value);
            }
        }
    }
}
