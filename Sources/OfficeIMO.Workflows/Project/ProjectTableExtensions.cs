using OfficeIMO.Core.Internal;
using System.Globalization;
using OfficeIMO.Csv;
using OfficeIMO.Excel;
using OfficeIMO.Project;

namespace OfficeIMO.Workflows;

/// <summary>Moves Project tables to and from CSV documents and Excel workbooks.</summary>
public static class ProjectTableExtensions {
    /// <summary>Creates a CSV document with the table's headers and rows.</summary>
    public static CsvDocument ToCsv(this ProjectDataTable table, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(table);
        cancellationToken.ThrowIfCancellationRequested();
        var csv = CsvDocument.Create().Headers(table.Headers.ToArray());
        foreach (var row in table.Rows) { cancellationToken.ThrowIfCancellationRequested(); csv.AddRow(row.Cast<object?>().ToArray()); }
        return csv;
    }

    /// <summary>Copies a CSV document into a table for <see cref="ProjectDocument.ImportTables"/>.</summary>
    public static ProjectDataTable ToProjectTable(this CsvDocument csv, int maxRows = 100000, int maxCells = 2000000, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(csv);
        cancellationToken.ThrowIfCancellationRequested();
        IEnumerable<IReadOnlyList<string?>> Rows() {
            foreach (var row in csv.AsEnumerable()) {
                cancellationToken.ThrowIfCancellationRequested();
                var values = new string?[row.FieldCount];
                for (int i = 0; i < values.Length; i++) values[i] = Invariant(row[i]);
                yield return values;
            }
        }
        return new ProjectDataTable(csv.Headers, Rows(), maxRows, maxCells);
    }

    /// <summary>Creates a workbook with one sheet per table and a sheet listing what the tables leave out. Cells hold text, so long numbers keep every digit. Dispose it when finished.</summary>
    public static ExcelDocument ToExcel(this ProjectDataExportResult export, ProjectExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ExcelOutput(export, options).Create(out report, cancellationToken));

    /// <summary>Creates a workbook with one sheet per table and a sheet listing what the tables leave out. Cells hold text, so long numbers keep every digit. Also returns the conversion report.</summary>
    internal static ExcelDocument ToExcel(this ProjectDataExportResult export, ProjectExcelExportOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        ExcelOutput(export, options).Create(out report, cancellationToken);

    /// <summary>Creates a workbook with one sheet per table and a sheet listing what the tables leave out. Cells hold text, so long numbers keep every digit. The work runs on the thread pool and returns the result with its report.</summary>
    public static Task<OfficeConversionResult<ExcelDocument>> ToExcelAsync(this ProjectDataExportResult export, ProjectExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        ExcelOutput(export, options).CreateAsync(cancellationToken);

    /// <summary>Saves the tables to an Excel file and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsExcel(this ProjectDataExportResult export, string path, ProjectExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        ExcelOutput(export, options).Save(path, cancellationToken);

    /// <summary>Writes the tables to a stream, which stays open, and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsExcel(this ProjectDataExportResult export, Stream stream, ProjectExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        ExcelOutput(export, options).Save(stream, cancellationToken);

    /// <summary>Asynchronously saves the tables to an Excel file and returns the conversion report.</summary>
    public static Task<OfficeConversionReport> SaveAsExcelAsync(this ProjectDataExportResult export, string path, ProjectExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        ExcelOutput(export, options).SaveAsync(path, cancellationToken);

    /// <summary>Asynchronously writes the tables to a stream, which stays open, and returns the conversion report.</summary>
    public static Task<OfficeConversionReport> SaveAsExcelAsync(this ProjectDataExportResult export, Stream stream, ProjectExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        ExcelOutput(export, options).SaveAsync(stream, cancellationToken);

    private static ProjectExportOutput<ExcelDocument> ExcelOutput(ProjectDataExportResult export, ProjectExcelExportOptions? options) {
        ArgumentNullException.ThrowIfNull(export);
        ProjectExcelExportOptions effective = (options ?? new ProjectExcelExportOptions()).Clone();
        effective.ValidateTables();
        return new ProjectExportOutput<ExcelDocument>("Excel", export.Tables.Sum(table => (long)table.Table.Rows.Count), export.Report.Diagnostics, effective,
            (_, token) => CreateExcel(export, token), document => document.ToBytes());
    }

    private static ExcelDocument CreateExcel(ProjectDataExportResult export, CancellationToken cancellationToken) {
        var document = ExcelDocument.Create();
        try {
            foreach (var mapped in export.Tables) {
                ValidateExcelGrid(mapped.Table.Rows.Count, mapped.Table.Headers.Count, mapped.Kind.ToString());
                var sheet = document.AddSheet(mapped.Kind.ToString());
                for (int c = 0; c < mapped.Table.Headers.Count; c++) sheet.Cell(1, c + 1).Value(mapped.Table.Headers[c]);
                for (int r = 0; r < mapped.Table.Rows.Count; r++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    for (int c = 0; c < mapped.Table.Headers.Count; c++) {
                        string? value = mapped.Table.Rows[r][c]; if (value != null) sheet.Cell(r + 2, c + 1).Value(value);
                    }
                }
                sheet.View.Freeze(1); sheet.AutoFitColumns(cancellationToken: cancellationToken);
            }
            var omissions = export.Report.Diagnostics;
            var notes = document.AddSheet("Transfer notes"); notes.Cell(1, 1).Value("Not included in these tables");
            for (int i = 0; i < omissions.Count; i++) notes.Cell(i + 2, 1).Value(omissions[i].Message);
            return document;
        } catch { document.Dispose(); throw; }
    }

    internal static void ValidateExcelGrid(int dataRowCount, int columnCount, string tableName) {
        if (dataRowCount < 0 || dataRowCount > ExcelA1.MaxRows - 1)
            throw new InvalidOperationException($"Project table '{tableName}' exceeds Excel's {ExcelA1.MaxRows:N0}-row worksheet limit including its header.");
        if (columnCount < 1 || columnCount > ExcelA1.MaxColumns)
            throw new InvalidOperationException($"Project table '{tableName}' exceeds Excel's {ExcelA1.MaxColumns:N0}-column worksheet limit.");
    }

    /// <summary>Copies a worksheet range into a table for <see cref="ProjectDocument.ImportTables"/>. The first row holds the headers.</summary>
    /// <param name="sheet">Source worksheet. Formula and error cells are rejected.</param>
    /// <param name="range">Range such as "A1:F20". Null reads the used range.</param>
    /// <param name="maxRows">Maximum data rows.</param>
    /// <param name="maxCells">Maximum data cells.</param>
    /// <param name="cancellationToken">Cancels the copy.</param>
    public static ProjectDataTable ToProjectTable(this ExcelSheet sheet, string? range = null,
        int maxRows = 100000, int maxCells = 2000000, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(sheet);
        cancellationToken.ThrowIfCancellationRequested();
        if (maxRows < 1 || maxCells < 1) throw new ArgumentOutOfRangeException(nameof(maxRows));
        if (!ExcelA1.TryParseRange(range ?? sheet.GetUsedRangeA1(), out int headerRow, out int firstColumn, out int lastRow, out int lastColumn))
            throw new ArgumentException("Enter a range such as A1:F20.", nameof(range));
        int dataRowCount = lastRow - headerRow, columnCount = lastColumn - firstColumn + 1;
        if (columnCount > 64) throw new InvalidDataException("A project table can have at most 64 columns.");
        if (dataRowCount > maxRows) throw new OfficeLimitExceededException(OfficeLimitOwners.Project, nameof(maxRows), maxRows, message: "The worksheet range exceeds the row limit.");
        if ((long)dataRowCount * columnCount > maxCells) throw new OfficeLimitExceededException(OfficeLimitOwners.Project, nameof(maxCells), maxCells, message: "The worksheet range exceeds the cell limit.");
        string? Cell(int row, int column) {
            if (!sheet.TryGetCellValueSnapshot(row, column, out var value) || value == null) return null;
            return value.Kind switch {
                ExcelCellValueKind.Formula or ExcelCellValueKind.Error => throw new InvalidDataException("Formula or error cell at row " + row + ", column " + column + " cannot be imported as project data."),
                ExcelCellValueKind.DateTime => Invariant(value.DateTimeValue),
                ExcelCellValueKind.Boolean => value.RawValue == "1" ? "true" : "false",
                ExcelCellValueKind.Number => OfficeInvariantDecimal.TryParseExact(value.RawValue, true, out decimal numeric)
                    ? numeric.ToString("0.############################", CultureInfo.InvariantCulture)
                    : throw new InvalidDataException("Numeric cell at row " + row + ", column " + column + " cannot be represented exactly as a project decimal."),
                ExcelCellValueKind.Text => value.Text,
                _ => throw new InvalidDataException("Unsupported cell kind at row " + row + ", column " + column + ".")
            };
        }
        var headers = Enumerable.Range(firstColumn, columnCount).Select(c => Cell(headerRow, c) ?? "").ToArray();
        IEnumerable<IReadOnlyList<string?>> Rows() {
            for (int r = 0; r < dataRowCount; r++) {
                cancellationToken.ThrowIfCancellationRequested();
                yield return Enumerable.Range(firstColumn, columnCount).Select(c => Cell(headerRow + r + 1, c)).ToArray();
            }
        }
        return new ProjectDataTable(headers, Rows(), maxRows, maxCells);
    }

    private static string? Invariant(object? value) => value switch {
        null or DBNull => null,
        string text => text,
        DateTime date when date.Kind == DateTimeKind.Unspecified => date.ToString("yyyy-MM-ddTHH:mm:ss.fffffff", CultureInfo.InvariantCulture),
        DateTime => throw new InvalidDataException("Project table dates must explicitly use DateTimeKind.Unspecified; timezone-bearing values are not converted implicitly."),
        bool flag => flag ? "true" : "false",
        double or float => OfficeIMO.OfficeRoundTripNumberText.FormatObject(value, CultureInfo.InvariantCulture),
        IFormattable formatted => formatted.ToString(null, CultureInfo.InvariantCulture),
        _ => throw new InvalidDataException("The input contains a value that has no portable project-table representation.")
    };
}
