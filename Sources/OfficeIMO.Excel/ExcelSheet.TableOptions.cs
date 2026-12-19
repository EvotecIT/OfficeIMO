using System.Data;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    private void ApplyTableAlignments(ExcelTable table, OfficeTableOptions? options) {
        if (options == null || options.Alignments.Count == 0 || table.Range == null) return;
        var (firstRow, firstColumn, lastRow, lastColumn) = ExcelA1.ParseRange(table.Range);
        for (int column = firstColumn; column <= lastColumn && column - firstColumn < options.Alignments.Count; column++) {
            if (options.Alignments[column - firstColumn] is not { } alignment) continue;
            var native = alignment switch {
                OfficeAlignment.Left or OfficeAlignment.Start => ExcelHorizontalAlignment.Left,
                OfficeAlignment.Center => ExcelHorizontalAlignment.Center,
                OfficeAlignment.Right or OfficeAlignment.End => ExcelHorizontalAlignment.Right,
                _ => ExcelHorizontalAlignment.Justify
            };
            for (int row = firstRow; row <= lastRow; row++) CellAlign(row, column, native);
        }
    }

    // Explicit tables already have flat columns. Count the selected width and reserve the header
    // before enumerating rows or calling user selectors and formatters.
    private static int FlatTableRowLimit(OfficeTableOptions? options, int columns) {
        if (options is not ExcelTableOptions { Projection: { } limits }) return int.MaxValue;
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(limits.MaxRows, nameof(limits.MaxRows));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(limits.MaxColumns, nameof(limits.MaxColumns));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(limits.MaxCells, nameof(limits.MaxCells));
        ExcelObjectTableProjection.EnsureRowsFromColumnLimit(columns, limits.MaxColumns);
        long rows = limits.MaxCells / columns - (options.IncludeHeaderRow ? 1 : 0);
        if (rows < 0) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, nameof(limits.MaxCells), limits.MaxCells, message: $"The table header exceeds the {limits.MaxCells}-cell materialization limit.");
        return (int)Math.Min(limits.MaxRows, rows);
    }

    private static void ValidateFlatTableSize(DataTable data, OfficeTableOptions? options, int columns) {
        int maximumRows = FlatTableRowLimit(options, columns);
        if (data.Rows.Count > maximumRows)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, options is ExcelTableOptions { Projection: { } limits } && maximumRows < limits.MaxRows ? "MaxCells" : "MaxRows",
                maximumRows, data.Rows.Count, $"AddTable exceeds the {maximumRows}-row materialization limit.");
    }

    private static DataTable ProjectDataTable(DataTable data, OfficeTableOptions options, int maximumColumns) {
        string[] names = ObjectDataHelpers.SelectTableColumns(data.Columns.Cast<DataColumn>().Select(column => column.ColumnName), options);
        if (names.Length == 0 || names.Length > maximumColumns)
            throw new ArgumentException("The selected columns are empty or exceed the native worksheet bounds.", nameof(data));
        ValidateFlatTableSize(data, options, names.Length);
        var projected = new DataTable(data.TableName);
        try {
            foreach (string name in names)
                projected.Columns.Add(ObjectDataHelpers.GetTableHeader(name, options),
                    options.Formatters.ContainsKey(name) ? typeof(string) : data.Columns[name]!.DataType);
            foreach (DataRow row in data.Rows)
                projected.Rows.Add(names.Select(name => ObjectDataHelpers.FormatTableValue(name,
                    row[name] is DBNull ? null : row[name], options) ?? DBNull.Value).ToArray());
            return projected;
        } catch {
            projected.Dispose();
            throw;
        }
    }
}
