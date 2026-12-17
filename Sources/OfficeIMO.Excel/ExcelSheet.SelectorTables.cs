using System.Data;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    /// <summary>Adds an attached native table using explicit AOT-safe column selectors and the ordinary table options.</summary>
    /// <remarks>Table column names must be nonblank and unique. Use WriteData when duplicate or blank display headers are needed.
    /// Excel tables have no visible caption, so a non-null <see cref="OfficeTableOptions.Caption"/> throws <see cref="NotSupportedException"/>.</remarks>
    #pragma warning disable RS0026, RS0027 // 4.0 replaces the earlier overloads; optional parameters stay last.
    public ExcelTable AddTable<T>(IEnumerable<T> rows,
        (string Header, Func<T, object?> Selector)[] columns,
        OfficeTableOptions? options = null, int row = 1, int column = 1, CancellationToken cancellationToken = default) {
    #pragma warning restore RS0026, RS0027
        ArgumentNullException.ThrowIfNull(rows);
        if (columns == null || columns.Length == 0) throw new ArgumentException("At least one column selector is required.", nameof(columns));
        ValidateTypedTableOrigin(row, column);
        ValidateTypedTableOptions(options);
        string[] sourceNames = columns.Select((field, index) => field.Header ?? $"Column{index + 1}").ToArray();
        string[] selectedNames = ObjectDataHelpers.SelectTableColumns(sourceNames, options);
        var selected = selectedNames.Select(name => columns[Array.IndexOf(sourceNames, name)]).ToArray();
        if (selected.Length == 0 || selected.Length > ExcelA1.MaxColumns - column + 1)
            throw new ArgumentException("The selected columns are empty or exceed the native worksheet bounds.", nameof(columns));
        using var data = new DataTable();
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < selected.Length; i++) {
            string header = selectedNames[i];
            if (string.IsNullOrWhiteSpace(header) || !names.Add(header))
                throw new ArgumentException("Table column names must be nonblank and unique.", nameof(columns));
            data.Columns.Add(header, typeof(object));
        }
        bool includeHeaderRow = options?.IncludeHeaderRow ?? true;
        CancellationToken cancellation = cancellationToken;
        cancellation.ThrowIfCancellationRequested();
        IReadOnlyList<T> items = MaterializeObjectRowsBounded(rows, includeHeaderRow, row, cancellation,
            FlatTableRowLimit(options, selected.Length));
        ValidateObjectExportDenseDimensions(items.Count, selected.Length, includeHeaderRow);
        foreach (T item in items) {
            cancellation.ThrowIfCancellationRequested();
            var values = new object?[selected.Length];
            for (int i = 0; i < selected.Length; i++) {
                cancellation.ThrowIfCancellationRequested();
                values[i] = selected[i].Selector?.Invoke(item) ?? DBNull.Value;
            }
            data.Rows.Add(values);
        }
        // Keep original member keys so the DataTable owner applies headers and formatters exactly once.
        cancellation.ThrowIfCancellationRequested();
        return AddTable(data, options, row, column, cancellation);
    }
}
