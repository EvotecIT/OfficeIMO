using System.Data;
using System.Globalization;
using System.Text;
using OfficeIMO.Excel;

namespace OfficeIMO.Reporting.Excel;

/// <summary>Saves reports as Excel workbooks.</summary>
public static partial class ReportExcelExtensions {
    /// <summary>Saves the report as an Excel workbook.</summary>
    /// <param name="report">The loaded report.</param>
    /// <param name="path">The file to write. An existing file stays untouched when the export fails.</param>
    /// <param name="data">The rows and parameter values, or null to use the ones attached by <see cref="ReportDocument.WithData"/> or saved in the report.</param>
    /// <param name="options">Output settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>What was written and every difference from the report's layout.</returns>
    /// <remarks>
    /// <see cref="ReportExcelExportOptions.Layout"/> picks rows per dataset or worksheets that look like the pages. Page
    /// worksheets may need small changes to box and font sizes so every value gets its own cell; the returned report lists them,
    /// and <see cref="OfficeLossPolicy.Fail"/> stops the export instead.
    /// </remarks>
    public static OfficeConversionReport SaveAsExcel(this ReportDocument report, string path, ReportData? data = null,
        ReportExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportExcelExportOptions.CreateEffective(options);
        return ReportExporter.Save(report, path, data, effective, OutputFor(effective), "Excel", WriterFor(effective), cancellationToken);
    }

    /// <summary>Writes the report as an Excel workbook to a stream and leaves the stream open.</summary>
    /// <remarks>
    /// <see cref="ReportExcelExportOptions.Layout"/> picks rows per dataset or worksheets that look like the pages. Page
    /// worksheets may need small changes to box and font sizes so every value gets its own cell; the returned report lists them,
    /// and <see cref="OfficeLossPolicy.Fail"/> stops the export instead.
    /// </remarks>
    public static OfficeConversionReport SaveAsExcel(this ReportDocument report, Stream destination, ReportData? data = null,
        ReportExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportExcelExportOptions.CreateEffective(options);
        return ReportExporter.Save(report, destination, data, effective, OutputFor(effective), "Excel", WriterFor(effective), cancellationToken);
    }

    /// <summary>Asynchronously saves the report as an Excel workbook.</summary>
    public static Task<OfficeConversionReport> SaveAsExcelAsync(this ReportDocument report, string path, ReportData? data = null,
        ReportExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportExcelExportOptions.CreateEffective(options);
        return ReportExporter.SaveAsync(report, path, data, effective, OutputFor(effective), "Excel", WriterFor(effective), cancellationToken);
    }

    /// <summary>Asynchronously writes the report as an Excel workbook to a stream and leaves the stream open.</summary>
    public static Task<OfficeConversionReport> SaveAsExcelAsync(this ReportDocument report, Stream destination, ReportData? data = null,
        ReportExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportExcelExportOptions.CreateEffective(options);
        return ReportExporter.SaveAsync(report, destination, data, effective, OutputFor(effective), "Excel", WriterFor(effective), cancellationToken);
    }

    private static ReportOutputs OutputFor(ReportExcelExportOptions options) =>
        options.Layout == ReportExcelLayout.Data ? ReportOutputs.ExcelData : ReportOutputs.ExcelPages;

    private static Func<ReportResult, Stream, CancellationToken, ReportWritten> WriterFor(ReportExcelExportOptions options) =>
        options.Layout == ReportExcelLayout.Data ? WriteData : (report, destination, token) => WritePages(report, destination, OfficeLossPolicy.Report, token);

    internal static ReportWritten WriteData(ReportResult report, Stream destination, CancellationToken cancellationToken) {
        report.Require(ReportOutputs.ExcelData);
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
        return new ReportWritten(report.Tables.Count());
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
