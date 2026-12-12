using System.Globalization;
using OfficeIMO.Access;
using OfficeIMO.Csv;
using OfficeIMO.Excel;

namespace OfficeIMO.Workflows;

/// <summary>Scalar table export counts, original database fingerprint when loaded and output representation notes.</summary>
public sealed record AccessTableExportReport(
    int SchemaVersion,
    string? SourceSha256,
    string Table,
    string Format,
    string OutputFile,
    long RowsWritten,
    IReadOnlyList<string> Notes);

/// <summary>Exports local Access data without opening links or executing database code.</summary>
public static class AccessDataWorkflow {
    /// <summary>Writes an attachment column into a new directory using generated file names.</summary>
    public static AccessAttachmentExportReport ExportAttachments(AccessDocument document, string tableName,
        string columnName, string outputDirectory, long maxRows = 1_000_000, long maxAttachmentBytes = 268_435_456,
        CancellationToken cancellationToken = default) =>
        AccessExtraction.ExportAttachments(document, tableName, columnName, outputDirectory, maxRows, maxAttachmentBytes, cancellationToken);

    /// <summary>Writes one scalar table to a new CSV or XLSX file. Existing output is never replaced, and a CSV export fails past <paramref name="maxCsvBytes"/>.</summary>
    public static AccessTableExportReport ExportTable(AccessDocument document, string tableName, string destination,
        long maxRows = 1_000_000, long maxCsvBytes = OfficeOutputOptions.DefaultMaxOutputBytes, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(tableName);
        ArgumentException.ThrowIfNullOrWhiteSpace(destination);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxRows);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxCsvBytes);
        cancellationToken.ThrowIfCancellationRequested();
        string extension = Path.GetExtension(destination);
        bool csv = extension.Equals(".csv", StringComparison.OrdinalIgnoreCase);
        if (!csv && !extension.Equals(".xlsx", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Choose a CSV or XLSX output path.", nameof(destination));
        AccessTable table = document.Tables[tableName];
        if (table.IsLinked || table.IsSystem) throw new NotSupportedException("Choose a local user table.");
        long count = table.RowCount;
        if (count > maxRows) throw new InvalidDataException("The selected Access table exceeds the configured row limit.");
        using AccessDataReader reader = table.OpenDataReader(cancellationToken);
        string[] columns = new string[reader.FieldCount];
        for (int ordinal = 0; ordinal < columns.Length; ordinal++) {
            Type type = reader.GetFieldType(ordinal);
            if (type == typeof(AccessComplexValue) || type == typeof(AccessOpaqueValue) || type == typeof(byte[]))
                throw new NotSupportedException("Access table export requires scalar columns. Use attachment export for attachment fields.");
            columns[ordinal] = reader.GetName(ordinal);
        }

        if (csv) {
            CsvDocument.WriteDataReader(destination, reader, new CsvSaveOptions {
                DateTimeFormat = "O",
                FormulaInjectionPolicy = CsvFormulaInjectionPolicy.Escape,
                FileConflict = OfficeFileConflictPolicy.Fail,
                MaxOutputBytes = maxCsvBytes
            }, cancellationToken);
        } else {
            using var workbook = ExcelDocument.CreateWriter(destination, new ExcelWriterOptions { FileConflict = OfficeFileConflictPolicy.Fail });
            workbook.WriteTable("Data", ReadRows(reader), columns, WriteExcelRow, cancellationToken);
        }

        string[] notes = csv
            ? ["CSV renders null and empty text as blank fields. Formula-like text is escaped with a leading apostrophe."]
            : ["Dates outside Excel's display range or millisecond precision are written as ISO text. Integers and decimals wider than 15 significant digits are written as text."];
        return new AccessTableExportReport(1, document.Inspection?.Sha256, table.Name, csv ? "csv" : "xlsx",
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
