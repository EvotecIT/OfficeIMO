using System.Diagnostics;
using System.Globalization;
using OfficeIMO.Access;
using OfficeIMO.Csv;
using OfficeIMO.Excel;

namespace OfficeIMO.Workflows;

/// <summary>Settings for saving one Access table as CSV or Excel.</summary>
[PowerForge.Fluent.Fluent]
public sealed class AccessTableExportOptions : OfficeOutputOptions {
    /// <summary>Largest number of rows to write. A larger table fails before any output is created.</summary>
    public long MaxRows { get; set; } = 1_000_000;

    /// <summary>Copies the settings.</summary>
    public AccessTableExportOptions Clone() => (AccessTableExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new AccessTableExportOptions { MaxRows = MaxRows };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Access table");
        if (Progress != null) throw new ArgumentException("Access table export reports no progress, so Progress must stay null.", nameof(Progress));
        if (FileConflict == OfficeFileConflictPolicy.Rename)
            throw new ArgumentException("Access table export writes to the given path, so FileConflict must be Replace or Fail.", nameof(FileConflict));
        if (LossPolicy == OfficeLossPolicy.Fail)
            throw new ArgumentException("Access table export describes its value formats in the report and does not detect loss per row, so LossPolicy must be Report.", nameof(LossPolicy));
        if (MaxRows < 1) throw new ArgumentOutOfRangeException(nameof(MaxRows), "The row limit must be positive.");
    }
}

/// <summary>Saves local Access tables in other formats without opening links or running database code.</summary>
public static class AccessTableExtensions {
    /// <summary>Saves the rows of one table as CSV.</summary>
    /// <remarks>Columns must hold single values; use <see cref="AccessTable.ExportAttachments"/> for attachments. Null and empty text both become
    /// blank fields, and text that starts like a formula gets a leading apostrophe.</remarks>
    public static OfficeConversionReport SaveAsCsv(this AccessTable table, string path, AccessTableExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        var settings = Effective(options);
        var timer = Stopwatch.StartNew();
        using AccessDataReader reader = OpenScalarReader(table, settings, cancellationToken, out _);
        OfficeConversionReport written = CsvDocument.WriteDataReader(path, reader, CsvSettings(settings), cancellationToken);
        return Report(table, "Csv", Path.GetFullPath(path), timer, CsvNote).WithAddedDiagnostics(written.Diagnostics);
    }

    /// <summary>Writes the rows of one table as CSV to a caller-owned stream, left open.</summary>
    /// <remarks>Columns must hold single values; use <see cref="AccessTable.ExportAttachments"/> for attachments. Null and empty text both become
    /// blank fields, and text that starts like a formula gets a leading apostrophe.</remarks>
#pragma warning disable RS0026 // The required string or Stream argument keeps the path and stream overloads unambiguous.
    public static OfficeConversionReport SaveAsCsv(this AccessTable table, Stream stream, AccessTableExportOptions? options = null,
#pragma warning restore RS0026
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        var settings = Effective(options);
        var timer = Stopwatch.StartNew();
        using AccessDataReader reader = OpenScalarReader(table, settings, cancellationToken, out _);
        OfficeConversionReport written = CsvDocument.WriteDataReader(stream, reader, CsvSettings(settings), leaveOpen: true, cancellationToken);
        return Report(table, "Csv", null, timer, CsvNote).WithAddedDiagnostics(written.Diagnostics);
    }

    /// <summary>Saves the rows of one table as an Excel workbook with a single Data sheet.</summary>
    /// <remarks>Columns must hold single values; use <see cref="AccessTable.ExportAttachments"/> for attachments. Dates that Excel cannot show
    /// and numbers with more than 15 significant digits are written as text.</remarks>
    public static OfficeConversionReport SaveAsExcel(this AccessTable table, string path, AccessTableExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        var settings = Effective(options);
        var timer = Stopwatch.StartNew();
        using AccessDataReader reader = OpenScalarReader(table, settings, cancellationToken, out string[] columns);
        using (var workbook = ExcelDocument.CreateWriter(path, new ExcelWriterOptions {
            FileConflict = settings.FileConflict, MaxOutputBytes = settings.MaxOutputBytes
        })) workbook.WriteTable("Data", ReadRows(reader), columns, WriteExcelRow, cancellationToken);
        return Report(table, "Excel", Path.GetFullPath(path), timer, ExcelNote);
    }

    /// <summary>Writes the rows of one table as an Excel workbook with a single Data sheet to a caller-owned stream, left open.</summary>
    /// <remarks>Columns must hold single values; use <see cref="AccessTable.ExportAttachments"/> for attachments. Dates that Excel cannot show
    /// and numbers with more than 15 significant digits are written as text.</remarks>
#pragma warning disable RS0026 // The required string or Stream argument keeps the path and stream overloads unambiguous.
    public static OfficeConversionReport SaveAsExcel(this AccessTable table, Stream stream, AccessTableExportOptions? options = null,
#pragma warning restore RS0026
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        var settings = Effective(options);
        var timer = Stopwatch.StartNew();
        using AccessDataReader reader = OpenScalarReader(table, settings, cancellationToken, out string[] columns);
        using (var workbook = ExcelDocument.CreateWriter(stream, new ExcelWriterOptions {
            MaxOutputBytes = settings.MaxOutputBytes,
            LeaveOpen = true
        })) workbook.WriteTable("Data", ReadRows(reader), columns, WriteExcelRow, cancellationToken);
        return Report(table, "Excel", null, timer, ExcelNote);
    }

    private const string CsvNote = "CSV renders null and empty text as blank fields. Formula-like text is escaped with a leading apostrophe.";

    private const string ExcelNote = "Dates outside Excel's display range or millisecond precision are written as ISO text. Integers and decimals wider than 15 significant digits are written as text.";

    private static CsvSaveOptions CsvSettings(AccessTableExportOptions settings) => new() {
        DateTimeFormat = "O",
        FormulaInjectionPolicy = CsvFormulaInjectionPolicy.Escape,
        FileConflict = settings.FileConflict,
        MaxOutputBytes = settings.MaxOutputBytes
    };

    private static AccessTableExportOptions Effective(AccessTableExportOptions? options) {
        var settings = options?.Clone() ?? new AccessTableExportOptions();
        settings.Validate();
        return settings;
    }

    private static AccessDataReader OpenScalarReader(AccessTable table, AccessTableExportOptions settings,
        CancellationToken cancellationToken, out string[] columns) {
        ArgumentNullException.ThrowIfNull(table);
        cancellationToken.ThrowIfCancellationRequested();
        if (table.IsLinked || table.IsSystem) throw new NotSupportedException("Choose a local user table.");
        if (table.RowCount > settings.MaxRows) throw new OfficeLimitExceededException("workflow", "MaxRows", settings.MaxRows, message: "The selected Access table exceeds the configured row limit.");
        AccessDataReader reader = table.OpenDataReader(cancellationToken);
        try {
            columns = new string[reader.FieldCount];
            for (int ordinal = 0; ordinal < columns.Length; ordinal++) {
                Type type = reader.GetFieldType(ordinal);
                if (type == typeof(AccessComplexValue) || type == typeof(AccessOpaqueValue) || type == typeof(byte[]))
                    throw new NotSupportedException("Access table export requires scalar columns. Use attachment export for attachment fields.");
                columns[ordinal] = reader.GetName(ordinal);
            }
            return reader;
        } catch {
            reader.Dispose();
            throw;
        }
    }

    private static OfficeConversionReport Report(AccessTable table, string target, string? outputPath, Stopwatch timer, string note) =>
        new("Access", target, outputPath, table.RowCount, timer.Elapsed, [
            new OfficeDiagnostic("ACCESS_TABLE_REPRESENTATION", OfficeDiagnosticSeverity.Information, note, table.Name, "Access")
        ]);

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
