using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;

namespace OfficeIMO.Reporting.Excel;

/// <summary>Exports prepared report data and pages to Excel workbooks.</summary>
public static partial class ReportExcelExtensions {
    /// <summary>Writes the prepared workbook to a file and replaces an existing destination only after a successful export.</summary>
    public static OfficeConversionReport SaveAsTabularXlsx(this ReportResult report, string path, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string destination = Path.GetFullPath(path);
        var timer = Stopwatch.StartNew();
        report.WriteFile(destination, ReportOutputs.TabularXlsx, stream => WriteTabularXlsx(report, stream, cancellationToken), cancellationToken);
        return new OfficeConversionReport("Prepared report", "Tabular XLSX", destination, report.Tables.Count(), timer.Elapsed);
    }

    /// <summary>Writes one worksheet per prepared dataset to a caller-owned stream.</summary>
    /// <remarks>
    /// A seekable stream receives only the completed workbook and is rewound after a successful export.
    /// Worksheet names follow the dataset names, shortened and numbered when needed to stay unique in the workbook.
    /// </remarks>
    public static OfficeConversionReport SaveAsTabularXlsx(this ReportResult report, Stream destination,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destination);
        var timer = Stopwatch.StartNew();
        OfficeStreamWriter.Write(destination, stream => WriteTabularXlsx(report, stream, cancellationToken));
        return new OfficeConversionReport("Prepared report", "Tabular XLSX", null, report.Tables.Count(), timer.Elapsed);
    }

    private static void WriteTabularXlsx(ReportResult report, Stream destination, CancellationToken cancellationToken) {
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
            var sheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (DataTable table in report.Tables) {
                workbook.WriteTable(UniqueSheetName(table.TableName, sheetNames), table, cancellationToken);
            }
        } catch {
            workbook.Abort();
            throw;
        }
    }

    /// <summary>Applies Excel's worksheet-name rules and numbers a name that is already taken, ignoring case.</summary>
    private static string UniqueSheetName(string name, HashSet<string> used) {
        string sanitized = SheetName(name, MaxSheetNameLength);
        if (used.Add(sanitized)) return sanitized;
        for (int suffix = 2; ; suffix++) {
            string number = " (" + suffix.ToString(CultureInfo.InvariantCulture) + ")";
            string candidate = SheetName(name, MaxSheetNameLength - number.Length) + number;
            if (used.Add(candidate)) return candidate;
        }
    }

    private const int MaxSheetNameLength = 31;

    private static string SheetName(string name, int maxLength) {
        var builder = new StringBuilder(name.Length);
        bool hasVisibleCharacter = false;
        foreach (char ch in name.Trim().Trim('\'', ' ')) {
            bool invalid = ch is ':' or '\\' or '/' or '?' or '*' or '[' or ']' || char.IsControl(ch);
            builder.Append(invalid ? '_' : ch);
            hasVisibleCharacter |= !invalid && !char.IsWhiteSpace(ch);
        }
        if (!hasVisibleCharacter) return "Sheet1";
        string value = builder.ToString().Trim();
        if (value.Length > maxLength) {
            int length = maxLength;
            if (char.IsHighSurrogate(value[length - 1]) && char.IsLowSurrogate(value[length])) length--;
            value = value.Substring(0, length);
        }
        // Shortening can expose a boundary apostrophe or whitespace (including U+00A0). Trim until the name is stable under
        // the worksheet writer's own normalization, so the uniqueness check sees the name the writer will use.
        string previous;
        do {
            previous = value;
            value = value.Trim().Trim('\'', ' ');
        } while (value.Length != previous.Length);
        return value.Length == 0 ? "Sheet1" : value;
    }

    private static void ValidateNumericCells(DataTable table, CancellationToken cancellationToken) {
        foreach (DataRow row in table.Rows) {
            cancellationToken.ThrowIfCancellationRequested();
            for (int column = 0; column < table.Columns.Count; column++) {
                object value = row[column];
                if (!CanWriteExcelNumber(value)) {
                    throw UnrepresentableExcelNumber($"{table.TableName}.{table.Columns[column].ColumnName}");
                }
            }
        }
    }

    internal static bool CanWriteExcelNumber(object value) =>
        !ExcelCell.IsWideNumber(value)
        && (value is not double d || (!double.IsInfinity(d) && !double.IsNaN(d)))
        && (value is not float f || (!float.IsInfinity(f) && !float.IsNaN(f)));

    private static ReportException UnrepresentableExcelNumber(string location) =>
        new("REPORT_XLSX_NUMBER", location, "The value cannot be emitted as an Excel numeric cell without changing its type or precision.");
}
