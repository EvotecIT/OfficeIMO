using System.Diagnostics.CodeAnalysis;
using OfficeIMO.Data;

namespace OfficeIMO.Excel {
    // Table rendering for ExcelReportBuilder.
    public sealed partial class ExcelReportBuilder {
        /// <summary>
        /// Flattens a sequence of objects into a table and renders it with a header row.
        /// Returns the editable native table.
        /// </summary>
        #pragma warning disable RS0026, RS0027 // 4.0 replaces the earlier overloads; optional parameters stay last.
        public ExcelTable AddTable<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)] T>(IEnumerable<T> items, string? title = null,
            System.Action<ObjectFlattenerOptions>? configure = null,
            ExcelTableStyle style = ExcelTableStyle.TableStyleMedium2,
            bool autoFilter = true,
            bool freezeHeaderRow = true,
            System.Action<ExcelTableVisualOptions>? visuals = null) {
        #pragma warning restore RS0026, RS0027
            if (!string.IsNullOrWhiteSpace(title)) Section(title!);

            var opts = new ObjectFlattenerOptions();
            configure?.Invoke(opts);
            int maximumDataRows = ExcelA1.MaxRows - _row;
            Func<int, string?> maxRowsGuidance = requiredRows => requiredRows > maximumDataRows
                ? $"Split the data across multiple worksheets; this table has room for at most {maximumDataRows} data rows after its title and header, and Excel's {ExcelA1.MaxRows}-row worksheet limit cannot be overridden."
                : null;
            opts.MaxRows = System.Math.Min(opts.MaxRows, maximumDataRows);
            Func<int, string?> maxColumnsGuidance = requiredColumns => requiredColumns > ExcelA1.MaxColumns
                ? $"Select fewer columns or split the data across multiple worksheets; Excel's {ExcelA1.MaxColumns}-column worksheet limit cannot be overridden."
                : null;
            opts.MaxColumns = System.Math.Min(opts.MaxColumns, ExcelA1.MaxColumns);
            var flattener = new ObjectFlattener();

            ObjectTableProjection projection = flattener.FlattenRows(
                items,
                opts,
                "AddTable",
                headerRowCount: 1,
                enforceEmptyProjectionLimits: false,
                rowLimitGuidance: maxRowsGuidance,
                columnLimitGuidance: maxColumnsGuidance);
            IReadOnlyList<System.Collections.Generic.Dictionary<string, object?>> rows = projection.Rows;
            if (rows.Count == 0) {
                Sheet.Cell(_row, 1).SetValue("(no data)");
                _row++;
                return Sheet.AddTable($"A{_row - 1}:A{_row - 1}", hasHeaderRow: false, name: title ?? "Table", style: style, includeAutoFilter: false);
            }

            // Pinned columns and priorities already ordered the projection; only an
            // unordered projection falls back to a stable alphabetical order.
            bool explicitOrder = opts.Columns != null
                || opts.PinnedFirst?.Length > 0
                || opts.PinnedLast?.Length > 0
                || opts.PropertyPriority.Count > 0;
            IReadOnlyList<string> paths = explicitOrder
                ? projection.Columns
                : projection.Columns.OrderBy(path => path, System.StringComparer.Ordinal).ToList();

            // If we still have no columns (e.g., row type exposes fields but no public properties),
            // degrade gracefully rather than producing an invalid table definition.
            if (paths.Count == 0) {
                Sheet.Cell(_row, 1).SetValue("(no tabular columns for row type)");
                _row++;
                return Sheet.AddTable($"A{_row - 1}:A{_row - 1}", hasHeaderRow: false, name: title ?? "Table", style: style, includeAutoFilter: false);
            }

            int headerRow = _row;
            var cells = new List<(int Row, int Column, object Value)>(System.Math.Max(1, (rows.Count + 1) * System.Math.Max(1, paths.Count)));
            var headersT = BuildTransformedHeaders(paths, opts);
            EnsureUniqueTableHeaders(headersT);
            for (int i = 0; i < headersT.Count; i++) {
                cells.Add((_row, i + 1, headersT[i]));
            }
            _row++;

            foreach (var dict in rows) {
                for (int i = 0; i < paths.Count; i++) {
                    dict.TryGetValue(paths[i], out var val);
                    cells.Add((_row, i + 1, val ?? string.Empty));
                }
                _row++;
            }
            Sheet.SetValues(cells);

            int lastRow = _row - 1;
            string start = $"A{headerRow}";
            string end = ColumnLetter(paths.Count) + lastRow.ToString();
            string range = start + ":" + end;

            var tableName = title ?? "Table";
            Sheet.AddTable(range, hasHeaderRow: true, name: tableName, style: style, includeAutoFilter: autoFilter);
            return new ExcelTable(Sheet, CompleteTable(range, paths, headersT, headerRow, lastRow, style, freezeHeaderRow, visuals));
        }

    }
}
