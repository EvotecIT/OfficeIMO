using OfficeIMO.Data;

namespace OfficeIMO.Excel {
    // Simple multi-column layout for placing lightweight blocks side by side.
    public sealed partial class ExcelReportBuilder {
        /// <summary>
        /// Column-scoped composer used by <see cref="Columns"/> to
        /// write simple sections into a single column while keeping track of vertical position.
        /// </summary>
        [PowerForge.Fluent.Fluent]
        public sealed class ColumnComposer {
            private readonly ExcelSheet _sheet;
            private readonly ExcelReportOptions _theme;
            private readonly int _baseCol;
            private readonly int _startRow;
            private int _row;
            private int _maxColUsed;
            private int? _maxTableColumns;
            private ExcelReportOverflowMode _overflowMode = ExcelReportOverflowMode.Throw;

            internal ColumnComposer(ExcelSheet sheet, ExcelReportOptions theme, int startRow, int baseCol) { _sheet = sheet; _theme = theme; _startRow = startRow; _row = startRow; _baseCol = baseCol; _maxColUsed = baseCol; }

            /// <summary>Total number of rows consumed by this column since it was created.</summary>
            public int RowsUsed => _row - _startRow;

            /// <summary>Total number of sheet columns used by this column content (>=1).</summary>
            public int ColumnsUsed => Math.Max(1, _maxColUsed - _baseCol + 1);

            internal void SetGridConstraints(int columnWidth, ExcelReportOverflowMode overflow) {
                _maxTableColumns = Math.Max(1, columnWidth);
                _overflowMode = overflow;
            }

            /// <summary>Adds vertical space.</summary>
            /// <param name="rows">Number of rows to skip. Nonpositive values use the theme spacing.</param>
            public ColumnComposer Spacer(int rows = -1) { _row += rows > 0 ? rows : _theme.DefaultSpacingRows; return this; }

            /// <summary>Writes a section header cell using the current theme's section style.</summary>
            public ColumnComposer Section(string text) {
                _sheet.Cell(_row, _baseCol).SetValue(text);
                _sheet.CellBold(_row, _baseCol, true);
                _sheet.CellBackground(_row, _baseCol, _theme.SectionHeaderFillHex);
                if (_baseCol > 0) _maxColUsed = Math.Max(_maxColUsed, _baseCol);
                _row++;
                return this;
            }

            /// <summary>Writes a single paragraph cell and advances the row.</summary>
            public ColumnComposer Paragraph(string text) {
                if (!string.IsNullOrEmpty(text)) { _sheet.Cell(_row, _baseCol).SetValue(text); _row++; }
                if (_baseCol > 0) _maxColUsed = Math.Max(_maxColUsed, _baseCol);
                return this;
            }

            /// <summary>Writes a bullet for each item (• text) in this column.</summary>
            public ColumnComposer BulletedList(IEnumerable<string> items) {
                if (items == null) return this;
                foreach (var item in items) { _sheet.Cell(_row, _baseCol).SetValue($"• {item}"); _row++; }
                if (_baseCol > 0) _maxColUsed = Math.Max(_maxColUsed, _baseCol);
                return this;
            }

            /// <summary>Writes a two-column key/value row with styled key cell.</summary>
            public ColumnComposer KeyValue(string key, object? value) {
                _sheet.Cell(_row, _baseCol).SetValue(key);
                _sheet.CellBold(_row, _baseCol, true);
                _sheet.CellBackground(_row, _baseCol, _theme.KeyFillHex);
                _sheet.Cell(_row, _baseCol + 1).SetValue(value ?? string.Empty);
                _maxColUsed = Math.Max(_maxColUsed, _baseCol + 1);
                _row++;
                return this;
            }

            /// <summary>Writes multiple key/value rows in order.</summary>
            public ColumnComposer KeyValues(IEnumerable<(string Key, object? Value)> pairs) {
                if (pairs == null) return this;
                foreach (var (k, v) in pairs) KeyValue(k, v);
                return this;
            }

            /// <summary>
            /// Renders a table inside this column starting at the current row and returns the editable native table.
            /// This variant avoids freezing panes to prevent conflicts when multiple tables are placed per sheet.
            /// </summary>
            public ExcelTable AddTable<[System.Diagnostics.CodeAnalysis.DynamicallyAccessedMembers(System.Diagnostics.CodeAnalysis.DynamicallyAccessedMemberTypes.PublicProperties | System.Diagnostics.CodeAnalysis.DynamicallyAccessedMemberTypes.PublicFields)] T>(IEnumerable<T> items, string? title = null,
                System.Action<ObjectFlattenerOptions>? configure = null,
                ExcelTableStyle style = ExcelTableStyle.TableStyleMedium2,
                bool autoFilter = true,
                System.Action<ExcelTableVisualOptions>? visuals = null) {
                if (!string.IsNullOrWhiteSpace(title)) Section(title!);

                var opts = new ObjectFlattenerOptions();
                configure?.Invoke(opts);
                opts.MaxColumns = System.Math.Min(opts.MaxColumns, ExcelA1.MaxColumns);
                var flattener = new ObjectFlattener();
                int availableSheetColumns = ExcelA1.MaxColumns - _baseCol + 1;
                int maximumRenderedColumns = _maxTableColumns.HasValue
                    ? Math.Min(_maxTableColumns.Value, availableSheetColumns)
                    : availableSheetColumns;
                int? renderedColumnCountForCellLimit = _maxTableColumns.HasValue &&
                                                       _overflowMode != ExcelReportOverflowMode.Throw
                    ? maximumRenderedColumns
                    : null;

                ObjectTableProjection projection = flattener.FlattenRows(
                    items,
                    opts,
                    "ColumnComposer AddTable",
                    headerRowCount: 1,
                    enforceEmptyProjectionLimits: false,
                    renderedColumnCountForCellLimit: renderedColumnCountForCellLimit);
                IReadOnlyList<Dictionary<string, object?>> rows = projection.Rows;
                if (rows.Count == 0) {
                    _sheet.Cell(_row, _baseCol).SetValue("(no data)");
                    _row++;
                    return _sheet.AddTable($"{ExcelReportBuilder.ColumnLetter(_baseCol)}{_row - 1}:{ExcelReportBuilder.ColumnLetter(_baseCol)}{_row - 1}", hasHeaderRow: false, name: title ?? "Table", style: style, includeAutoFilter: false);
                }

                List<string> paths = opts.Columns == null
                    ? projection.Columns.OrderBy(path => path, System.StringComparer.Ordinal).ToList()
                    : projection.Columns.ToList();
                if (paths.Count == 0) {
                    _sheet.Cell(_row, _baseCol).SetValue("(no tabular columns)");
                    _row++;
                    return _sheet.AddTable($"{ExcelReportBuilder.ColumnLetter(_baseCol)}{_row - 1}:{ExcelReportBuilder.ColumnLetter(_baseCol)}{_row - 1}", hasHeaderRow: false, name: title ?? "Table", style: style, includeAutoFilter: false);
                }

                int headerRow = _row;
                // Enforce fixed-grid overflow behavior if configured
                List<string> effPaths = paths;
                bool summarize = false;
                List<string>? summarizedPaths = null;
                List<string>? summarizedLabels = null;
                if (paths.Count > maximumRenderedColumns) {
                    if (_overflowMode == ExcelReportOverflowMode.Throw)
                        throw new InvalidOperationException($"Table has {paths.Count} columns but only {maximumRenderedColumns} fit in the fixed grid and worksheet boundary. Increase columnWidth, move the table, or use ColumnsAdaptive(...).");
                    if (_overflowMode == ExcelReportOverflowMode.Shrink) {
                        effPaths = paths.Take(maximumRenderedColumns).ToList();
                        _sheet.EffectiveExecution.ReportInfo($"[Columns Shrink] Sheet='{_sheet.Name}', baseCol={_baseCol}, kept={effPaths.Count}, dropped={paths.Count - effPaths.Count}");
                    } else if (_overflowMode == ExcelReportOverflowMode.Summarize) {
                        int keep = Math.Max(0, maximumRenderedColumns - 1);
                        if (keep <= 0) {
                            effPaths = new List<string> { "__More__" };
                        } else {
                            effPaths = paths.Take(keep).ToList();
                            effPaths.Add("__More__");
                        }
                        summarize = true;
                        summarizedPaths = paths.Skip(keep).ToList();
                        summarizedLabels = BuildTransformedHeaders(summarizedPaths, opts);
                        _sheet.EffectiveExecution.ReportInfo($"[Columns Summarize] Sheet='{_sheet.Name}', baseCol={_baseCol}, kept={(effPaths.Contains("__More__") ? effPaths.Count - 1 : effPaths.Count)}, summarized={paths.Count - (effPaths.Contains("__More__") ? effPaths.Count - 1 : effPaths.Count)}");
                    }
                }

                if (effPaths.Count > availableSheetColumns) {
                    throw new InvalidDataException(
                        $"ColumnComposer AddTable exceeds the {availableSheetColumns}-column worksheet boundary at column {_baseCol}.");
                }

                var headersT = effPaths.Select(p => p == "__More__" ? "More" : ExcelReportBuilder.TransformHeader(p, opts)).ToList();
                var usedHeaders = new System.Collections.Generic.HashSet<string>(System.StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < headersT.Count; i++) {
                    string baseName = string.IsNullOrWhiteSpace(headersT[i]) ? $"Column{i + 1}" : headersT[i];
                    string candidate = baseName; int suffix = 2;
                    while (!usedHeaders.Add(candidate)) candidate = $"{baseName} ({suffix++})";
                    headersT[i] = candidate;
                }

                var cells = new List<(int Row, int Column, object Value)>(System.Math.Max(1, (rows.Count + 1) * System.Math.Max(1, headersT.Count)));
                for (int i = 0; i < headersT.Count; i++) {
                    cells.Add((headerRow, _baseCol + i, headersT[i]));
                }
                _row++;
                foreach (var dict in rows) {
                    if (summarize) {
                        string more = string.Empty;
                        if (summarizedPaths != null && summarizedLabels != null) {
                            var parts = new System.Collections.Generic.List<string>(summarizedPaths.Count);
                            for (int omittedIndex = 0; omittedIndex < summarizedPaths.Count; omittedIndex++) {
                                var p = summarizedPaths[omittedIndex];
                                dict.TryGetValue(p, out var v);
                                var label = summarizedLabels[omittedIndex];
                                parts.Add(string.Concat(label, "=", v?.ToString() ?? string.Empty));
                            }
                            more = string.Join("; ", parts);
                        }
                        for (int i = 0; i < effPaths.Count; i++) {
                            object? val;
                            if (effPaths[i] == "__More__") val = more; else { dict.TryGetValue(effPaths[i], out val); }
                            cells.Add((_row, _baseCol + i, val ?? string.Empty));
                        }
                    } else {
                        for (int i = 0; i < effPaths.Count; i++) {
                            dict.TryGetValue(effPaths[i], out var val);
                            cells.Add((_row, _baseCol + i, val ?? string.Empty));
                        }
                    }
                    _row++;
                }

                _sheet.SetValues(cells);

                int lastRow = _row - 1;
                string start = ExcelReportBuilder.ColumnLetter(_baseCol) + headerRow.ToString();
                string end = ExcelReportBuilder.ColumnLetter(_baseCol + headersT.Count - 1) + lastRow.ToString();
                string range = start + ":" + end;

                string tableName = title ?? "Table";
                _sheet.AddTable(range, hasHeaderRow: true, name: tableName, style: style, includeAutoFilter: autoFilter);

                var viz = new ExcelTableVisualOptions(); visuals?.Invoke(viz);
                _sheet.SetTableStyle(range, style, viz.ShowFirstColumn, viz.ShowLastColumn, viz.ShowRowStripes, viz.ShowColumnStripes);
                for (int i = 0; i < headersT.Count; i++) {
                    string hdr = headersT[i];
                    string colRange = $"{ExcelReportBuilder.ColumnLetter(_baseCol + i)}{headerRow + 1}:{ExcelReportBuilder.ColumnLetter(_baseCol + i)}{_row - 1}";
                    if (viz.NumericColumnFormats.TryGetValue(hdr, out var fmt))
                        _sheet.ColumnStyleByHeader(hdr).SetNumberFormat(fmt);
                    else if (viz.NumericColumnDecimals.TryGetValue(hdr, out var dec))
                        _sheet.ColumnStyleByHeader(hdr).Number(dec);
                    if (viz.DataBars.TryGetValue(hdr, out var color))
                        _sheet.CreateConditionalDataBar(colRange, color);
                    if (viz.IconSets.TryGetValue(hdr, out var icon))
                        _sheet.CreateConditionalIconSet(colRange, icon.IconSet, icon.ShowValue, icon.ReverseOrder, icon.PercentThresholds, icon.NumberThresholds);
                    else if (viz.IconSetColumns.Contains(hdr))
                        _sheet.CreateConditionalIconSet(colRange, ExcelIconSet.ThreeTrafficLights1, showValue: true, reverseIconOrder: false, percentThresholds: null, numberThresholds: null);
                }

                // Track used width for adaptive column placement
                int usedCols = Math.Max(1, headersT.Count);
                _maxColUsed = Math.Max(_maxColUsed, _baseCol + usedCols - 1);
                return new ExcelTable(_sheet, range);
            }

            /// <summary>
            /// Splits the current column region into horizontal sub-columns, rendering each via a nested ColumnComposer.
            /// Advances the parent column by the tallest child block and applies a spacer afterwards.
            /// </summary>
            /// <param name="count">Number of sub-columns to create.</param>
            /// <param name="configure">Callback receiving the nested ColumnComposer instances.</param>
            /// <param name="columnWidth">Width per sub-column in grid columns.</param>
            /// <param name="gutter">Spacing between sub-columns in grid columns.</param>
            /// <param name="overflow">Specifies how content that exceeds the allocated width should be handled.</param>
            public ColumnComposer Columns(int count, Action<ColumnComposer[]> configure, int columnWidth = 3, int gutter = 1, ExcelReportOverflowMode overflow = ExcelReportOverflowMode.Throw) {
                if (count <= 1) return this;
                int startRow = _row;
                var cols = new ColumnComposer[count];
                int baseCol = _baseCol;
                for (int i = 0; i < count; i++) {
                    cols[i] = new ColumnComposer(_sheet, _theme, startRow, baseCol);
                    cols[i].SetGridConstraints(columnWidth, overflow);
                    baseCol += columnWidth + gutter;
                }
                configure?.Invoke(cols);
                int maxRows = 0;
                foreach (var c in cols) {
                    if (c.RowsUsed > maxRows) maxRows = c.RowsUsed;
                }
                _row = startRow + maxRows;
                return Spacer();
            }
        }

        /// <summary>
        /// Places N columns side-by-side starting at the current row. Each action receives a ColumnComposer
        /// scoped to its own column. The main composer advances to the maximum height used by the columns.
        /// </summary>
        /// <param name="count">Number of columns (2–4 recommended).</param>
        /// <param name="configure">Callback that receives an array of ColumnComposer objects.</param>
        /// <param name="columnWidth">Width per column in grid columns (for relative positioning only).</param>
        /// <param name="gutter">Spacing between columns in grid columns.</param>
        /// <param name="overflow">Specifies how to handle content that exceeds the allocated width of a column.</param>
        public ExcelReportBuilder Columns(int count, Action<ColumnComposer[]> configure, int columnWidth = 3, int gutter = 1, ExcelReportOverflowMode overflow = ExcelReportOverflowMode.Throw) {
            if (count <= 1) return this;
            int startRow = _row;
            var cols = new ColumnComposer[count];
            int baseCol = 1;
            for (int i = 0; i < count; i++) {
                cols[i] = new ColumnComposer(Sheet, _theme, startRow, baseCol);
                cols[i].SetGridConstraints(columnWidth, overflow);
                baseCol += columnWidth + gutter;
            }
            configure?.Invoke(cols);
            int maxRows = 0; foreach (var c in cols) if (c.RowsUsed > maxRows) maxRows = c.RowsUsed;
            _row = startRow + maxRows;
            return Spacer();
        }

        /// <summary>
        /// Places columns left-to-right starting at the current row using adaptive widths derived from each column's content.
        /// Each column is rendered at the computed base column and the next column starts at (previous end + 1 + gutter).
        /// </summary>
        public ExcelReportBuilder ColumnsAdaptive(IReadOnlyList<Action<ColumnComposer>> builders, int gutter = 1) {
            if (builders == null || builders.Count == 0) return this;
            int startRow = _row;
            int baseCol = 1;
            int maxRows = 0;
            foreach (var b in builders) {
                if (b == null) continue;
                var col = new ColumnComposer(Sheet, _theme, startRow, baseCol);
                b(col);
                maxRows = Math.Max(maxRows, col.RowsUsed);
                baseCol += col.ColumnsUsed + Math.Max(0, gutter);
            }
            _row = startRow + maxRows;
            return Spacer();
        }

        /// <summary>
        /// Renders multiple rows of adaptive columns. Each inner list is a left-to-right band; rows stack vertically.
        /// </summary>
        public ExcelReportBuilder ColumnsAdaptiveRows(IReadOnlyList<IReadOnlyList<Action<ColumnComposer>>> rows, int gutter = 1) {
            if (rows == null || rows.Count == 0) return this;
            foreach (var row in rows) {
                ColumnsAdaptive(row, gutter);
            }
            return this;
        }

        /// <summary>
        /// Renders a sequence of column blocks left-to-right using a fixed number of columns per band.
        /// Each band uses <see cref="Columns(int, Action{ColumnComposer[]}, int, int, ExcelReportOverflowMode)"/> under the hood and advances
        /// the composer by the tallest block in that band.
        /// </summary>
        public ExcelReportBuilder FlowColumns(IReadOnlyList<IReadOnlyList<Action<ColumnComposer>>> columnGroups, int columnWidth = 12, int gutter = 2) {
            if (columnGroups == null || columnGroups.Count == 0) {
                return this;
            }

            int columns = columnGroups.Count;
            int index = 0;
            while (true) {
                bool any = false;
                for (int i = 0; i < columns; i++) {
                    var group = columnGroups[i];
                    if (group != null && index < group.Count) {
                        any = true;
                        break;
                    }
                }

                if (!any) {
                    break;
                }

                Columns(columns, cols => {
                    for (int i = 0; i < columns; i++) {
                        var group = columnGroups[i];
                        if (group != null && index < group.Count) {
                            group[index](cols[i]);
                        }
                    }
                }, columnWidth, gutter);

                index++;
            }

            return this;
        }
    }
}
