using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const int ProvidedHeaderTableColumnFastPathLimit = 64;

        /// <summary>
        /// Enables a totals row for the table covering <paramref name="range"/> and assigns per-column functions by header name.
        /// Supported functions are those in TotalsRowFunctionValues (Sum, Average, Count, Min, Max, etc.) except Custom, which needs a formula.
        /// A later call rewrites generated cells; formulas and values written by the caller are kept.
        /// </summary>
        /// <param name="range">Address of the table range (for example, "A1:D10") whose totals row should be displayed.</param>
        /// <param name="byHeader">Mapping of table header names to the totals function that should be applied for each column.</param>
        internal void SetTableTotals(string range, System.Collections.Generic.Dictionary<string, ExcelTableTotalsFunction> byHeader) {
            if (string.IsNullOrWhiteSpace(range)) throw new System.ArgumentNullException(nameof(range));
            System.ArgumentNullException.ThrowIfNull(byHeader);

            SetTableTotalsCore(range, byHeader, throwIfMissing: false);
        }

        /// <summary>
        /// Enables a totals row for the named table and assigns per-column functions by header name.
        /// </summary>
        /// <param name="tableName">Table name or display name.</param>
        /// <param name="byHeader">Mapping of table header names to totals functions.</param>
        internal void SetTableTotalsByName(string tableName, System.Collections.Generic.IDictionary<string, ExcelTableTotalsFunction> byHeader) {
            if (string.IsNullOrWhiteSpace(tableName)) throw new System.ArgumentNullException(nameof(tableName));
            System.ArgumentNullException.ThrowIfNull(byHeader);

            SetTableTotalsCore(tableName, byHeader, throwIfMissing: true);
        }

        /// <summary>
        /// Clears totals-row settings for the table identified by range, name, or display name.
        /// </summary>
        /// <param name="tableOrRange">Table range, name, or display name.</param>
        internal void ClearTableTotals(string tableOrRange) {
            if (string.IsNullOrWhiteSpace(tableOrRange)) throw new System.ArgumentNullException(nameof(tableOrRange));
            MaterializePendingDirectCellValues();

            WriteLock(() => {
                ExcelPartRef tablePart = FindTablePartByRangeNameOrDisplayName(tableOrRange);
                if (tablePart.IsNone) {
                    throw new InvalidOperationException($"Table '{tableOrRange}' was not found on worksheet '{Name}'.");
                }
                OfficeXmlNode table = tablePart.Root;

                if ((ReadLayoutUInt32(table, "totalsRowCount") ?? 0U) > 0U &&
                    ExcelA1.TryParseRange(table.Attribute("ref") ?? string.Empty, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn) &&
                    lastRow > firstRow + (int)(ReadLayoutUInt32(table, "headerRowCount") ?? 1U)) {
                    // Removing the totals row removes its cells, as in Excel.
                    for (int column = firstColumn; column <= lastColumn; column++) {
                        ExcelGridCell? cell = TryGetExistingCell(lastRow, column);
                        if (cell == null) continue;
                        cell.CellFormula = null;
                        cell.ValueText = null;
                        cell.InlineString = default;
                        cell.ValueType = null;
                    }

                    _excelDocument.InvalidateTableLayouts();
                    table.SetAttribute("ref", ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(lastRow - 1, lastColumn));
                    ClearCellTextSharedStringCache();
                    _hasWorksheetMutations = true;
                }

                table.SetBooleanAttribute("totalsRowShown", false);
                table.SetUInt32Attribute("totalsRowCount", 0U);
                foreach (OfficeXmlNode tableColumn in TableColumnsOf(table)) {
                    tableColumn.SetAttribute("totalsRowFunction", null);
                    tableColumn.Child(OfficeXmlNamespaces.SpreadsheetML, "totalsRowFormula").Remove();
                    tableColumn.SetAttribute("totalsRowLabel", null);
                }

                DeferPartSave(tablePart);
            });
        }

        /// <summary>
        /// Updates the visual style flags for the table identified by range, name, or display name.
        /// </summary>
        /// <param name="tableOrRange">Table range, name, or display name.</param>
        /// <param name="style">Table style to apply.</param>
        /// <param name="firstColumn">Optional first-column emphasis flag.</param>
        /// <param name="lastColumn">Optional last-column emphasis flag.</param>
        /// <param name="bandedRows">Optional row stripe flag.</param>
        /// <param name="bandedColumns">Optional column stripe flag.</param>
        [PowerForge.Fluent.FluentMutator]
        internal void SetTableStyle(
            string tableOrRange,
            ExcelTableStyle? style,
            bool? firstColumn = null,
            bool? lastColumn = null,
            bool? bandedRows = null,
            bool? bandedColumns = null) {
            if (string.IsNullOrWhiteSpace(tableOrRange)) throw new System.ArgumentNullException(nameof(tableOrRange));

            WriteLock(() => {
                bool updatedDirectMetadata = style.HasValue && _excelDocument.TrySetDirectTableStyleMetadata(
                    this,
                    tableOrRange,
                    style.Value,
                    firstColumn,
                    lastColumn,
                    bandedRows,
                    bandedColumns);

                ExcelPartRef tablePart = FindTablePartByRangeNameOrDisplayName(tableOrRange);
                if (tablePart.IsNone) {
                    if (updatedDirectMetadata) {
                        return;
                    }

                    throw new InvalidOperationException($"Table '{tableOrRange}' was not found on worksheet '{Name}'.");
                }
                OfficeXmlNode table = tablePart.Root;

                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode styleInfo = table.Child(spreadsheet, "tableStyleInfo");
                if (styleInfo.IsNone) {
                    styleInfo = table.InsertBefore(table.CreateElement(spreadsheet, "tableStyleInfo"), table.Child(spreadsheet, "extLst"));
                }

                if (style.HasValue) styleInfo.SetAttribute("name", style.Value == ExcelTableStyle.None ? null : style.Value.ToString());
                if (firstColumn.HasValue) styleInfo.SetBooleanAttribute("showFirstColumn", firstColumn);
                if (lastColumn.HasValue) styleInfo.SetBooleanAttribute("showLastColumn", lastColumn);
                if (bandedRows.HasValue) styleInfo.SetBooleanAttribute("showRowStripes", bandedRows);
                if (bandedColumns.HasValue) styleInfo.SetBooleanAttribute("showColumnStripes", bandedColumns);

                DeferPartSave(tablePart);
            });
        }

        private void SetTableTotalsCore(string tableOrRange, System.Collections.Generic.IDictionary<string, ExcelTableTotalsFunction> byHeader, bool throwIfMissing) {
            var totalsByHeader = new System.Collections.Generic.Dictionary<string, ExcelTableTotalsFunction>(System.StringComparer.OrdinalIgnoreCase);
            foreach (var entry in byHeader) {
                if (entry.Value == ExcelTableTotalsFunction.Custom) {
                    throw new ArgumentException($"Column '{entry.Key}' cannot use Custom here: this mapping has no formula. Write the totals cell with CellFormula.", nameof(byHeader));
                }

                totalsByHeader[entry.Key] = entry.Value;
            }

            MaterializeDeferredDataSetImportIfNeeded();
            MaterializePendingDirectCellValues();
            int totalsRow = 0;
            int firstColumn = 0;
            int lastColumn = 0;
            var labels = new List<(int Column, string Text)>();
            var formulas = new List<(int Column, string Formula)>();
            var cleared = new List<int>();
            WriteLock(() => {
                ExcelPartRef tablePart = FindTablePartByRangeNameOrDisplayName(tableOrRange);
                if (tablePart.IsNone) {
                    if (throwIfMissing) {
                        throw new InvalidOperationException($"Table '{tableOrRange}' was not found on worksheet '{Name}'.");
                    }

                    return;
                }
                _excelDocument.MarkPackageDirty();
                OfficeXmlNode table = tablePart.Root;

                if (!ExcelA1.TryParseRange(table.Attribute("ref") ?? string.Empty, out int firstRow, out firstColumn, out int lastRow, out lastColumn)) {
                    throw new InvalidOperationException($"Table '{tableOrRange}' has no valid range.");
                }

                int headerRows = (int)(ReadLayoutUInt32(table, "headerRowCount") ?? 1U);
                bool hasTotalsRow = (ReadLayoutUInt32(table, "totalsRowCount") ?? 0U) > 0U;
                bool hasDataRows = lastRow > firstRow + headerRows - 1 + 1;
                if (hasTotalsRow) {
                    totalsRow = lastRow;
                } else if (hasDataRows && (IsTableRowEmpty(lastRow, firstColumn, lastColumn) || IsAuthoredTotalsRow(lastRow, firstColumn, lastColumn))) {
                    // A blank last row, or one the caller already wrote as totals, becomes the totals row.
                    totalsRow = lastRow;
                } else {
                    // The totals row goes below the data so no data row turns into totals.
                    totalsRow = lastRow + 1;
                    if (!IsTableRowEmpty(totalsRow, firstColumn, lastColumn)) {
                        throw new InvalidOperationException(
                            $"Cannot add a totals row to table '{table.Attribute("name")}': row {totalsRow.ToString(System.Globalization.CultureInfo.InvariantCulture)} below the table is not empty.");
                    }

                    _excelDocument.InvalidateTableLayouts();
                    table.SetAttribute("ref", ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(totalsRow, lastColumn));
                }

                OfficeXmlNode autoFilter = table.Child(OfficeXmlNamespaces.SpreadsheetML, "autoFilter");
                if (autoFilter.Exists) {
                    autoFilter.SetAttribute("ref", ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(totalsRow - 1, lastColumn));
                }

                table.SetBooleanAttribute("totalsRowShown", true);
                table.SetUInt32Attribute("totalsRowCount", 1U);
                OfficeXmlNode tableColumns = table.Child(OfficeXmlNamespaces.SpreadsheetML, "tableColumns");
                if (tableColumns.IsNone) throw new InvalidOperationException("Table columns are missing.");
                string tableName = table.Attribute("displayName") ?? table.Attribute("name") ?? string.Empty;
                int column = firstColumn;
                bool firstTableColumn = true;
                foreach (OfficeXmlNode tc in tableColumns.Children(OfficeXmlNamespaces.SpreadsheetML, "tableColumn")) {
                    string name = Utilities.ExcelSanitizer.DecodeXString(tc.Attribute("name") ?? string.Empty);
                    if (totalsByHeader.TryGetValue(name, out var fn)) {
                        // Generated cells follow the column's function; anything else the caller wrote is kept.
                        bool generated = HoldsGeneratedTotals(TryGetExistingCell(totalsRow, column), tc, tableName, name, fn);
                        bool writable = generated || IsTableRowEmpty(totalsRow, column, column);
                        tc.SetAttribute("totalsRowFunction", fn.ToOpenXmlToken());
                        string? formula = GeneratedTotalsFormula(fn, tableName, name);
                        if (generated) cleared.Add(column);
                        if (writable && formula != null) {
                            tc.SetAttribute("totalsRowLabel", null);
                            formulas.Add((column, formula));
                        }
                    } else if (firstTableColumn && tc.Attribute("totalsRowFunction") == null && IsTableRowEmpty(totalsRow, column, column)) {
                        // Excel labels the first totals cell when it carries no function.
                        string label = tc.Attribute("totalsRowLabel") ?? "Total";
                        tc.SetAttribute("totalsRowLabel", label);
                        labels.Add((column, label));
                    }

                    firstTableColumn = false;
                    column++;
                }

                DeferPartSave(tablePart);
            });

            if (totalsRow <= 0) return;
            foreach (int column in cleared) {
                string cell = ExcelA1.CellReference(totalsRow, column);
                ClearRange(cell + ":" + cell, ExcelClearOptions.Values | ExcelClearOptions.Formulas);
            }

            foreach ((int labelColumn, string text) in labels) CellValue(totalsRow, labelColumn, text);
            foreach ((int formulaColumn, string formula) in formulas) CellFormula(totalsRow, formulaColumn, formula);
            if (formulas.Count > 0) CacheUncachedFormulaResults(totalsRow, firstColumn, totalsRow, lastColumn);
        }

        /// <summary>A generated totals cell holds the formula of the column's current function, or its label until a function replaces it.</summary>
        private bool HoldsGeneratedTotals(ExcelGridCell? cell, OfficeXmlNode column, string tableName, string columnName, ExcelTableTotalsFunction next) {
            if (cell == null) return false;
            if (cell.CellFormula == null) {
                return next != ExcelTableTotalsFunction.None && column.Attribute("totalsRowLabel") is string label && GetCellAutoFitText(cell) == label;
            }

            string? generated = null;
            if (column.Attribute("totalsRowFunction") is { } token) {
                if (!ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out ExcelTableTotalsFunction current)) {
                    throw new FormatException("Invalid table totals function.");
                }
                generated = GeneratedTotalsFormula(current, tableName, columnName);
            }
            return generated != null && string.Equals(cell.CellFormula.Text?.TrimStart('=', ' '), generated, StringComparison.OrdinalIgnoreCase);
        }

        private static string? GeneratedTotalsFormula(ExcelTableTotalsFunction function, string tableName, string columnName) {
            int? subtotal = GetSubtotalFunctionNumber(function);
            return subtotal.HasValue && tableName.Length > 0
                ? "SUBTOTAL(" + subtotal.Value.ToString(System.Globalization.CultureInfo.InvariantCulture) + "," +
                    tableName + "[" + EscapeStructuredReferenceColumnName(columnName) + "])"
                : null;
        }

        private bool IsTableRowEmpty(int row, int firstColumn, int lastColumn) {
            for (int column = firstColumn; column <= lastColumn; column++) {
                ExcelGridCell? cell = TryGetExistingCell(row, column);
                if (cell != null && (cell.ValueText != null || cell.CellFormula != null || cell.InlineString.Exists)) return false;
            }

            return true;
        }

        /// <summary>A row whose first cell reads "Total" or that holds SUBTOTAL formulas already is the totals row.</summary>
        private bool IsAuthoredTotalsRow(int row, int firstColumn, int lastColumn) {
            ExcelGridCell? label = TryGetExistingCell(row, firstColumn);
            if (label != null && label.CellFormula == null) {
                string text = GetCellAutoFitText(label).Trim();
                if (text.Equals("Total", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("Totals", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("Grand Total", StringComparison.OrdinalIgnoreCase)) {
                    return true;
                }
            }

            for (int column = firstColumn; column <= lastColumn; column++) {
                string? formula = TryGetExistingCell(row, column)?.CellFormula?.Text;
                if (formula != null && formula.TrimStart('=', ' ').StartsWith("SUBTOTAL(", StringComparison.OrdinalIgnoreCase)) return true;
            }

            return false;
        }

        private static int? GetSubtotalFunctionNumber(ExcelTableTotalsFunction function) => function switch {
            ExcelTableTotalsFunction.Average => 101,
            ExcelTableTotalsFunction.CountNumbers => 102,
            ExcelTableTotalsFunction.Count => 103,
            ExcelTableTotalsFunction.Maximum => 104,
            ExcelTableTotalsFunction.Minimum => 105,
            ExcelTableTotalsFunction.StandardDeviation => 107,
            ExcelTableTotalsFunction.Sum => 109,
            ExcelTableTotalsFunction.Variance => 110,
            _ => null
        };

        private static string EscapeStructuredReferenceColumnName(string name) {
            var builder = new System.Text.StringBuilder(name.Length);
            foreach (char value in name) {
                if (value is '[' or ']' or '#' or '\'') builder.Append('\'');
                builder.Append(value);
            }

            return builder.ToString();
        }

        private static OfficeXmlNode.ChildList TableColumnsOf(OfficeXmlNode table) =>
            table.Child(OfficeXmlNamespaces.SpreadsheetML, "tableColumns").Children(OfficeXmlNamespaces.SpreadsheetML, "tableColumn");

        private ExcelPartRef FindTablePartByRangeNameOrDisplayName(string tableOrRange, bool matchRange = true) {
            foreach (ExcelPartRef part in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = part.Root;
                if (table.Exists && ((matchRange && string.Equals(table.Attribute("ref"), tableOrRange, StringComparison.OrdinalIgnoreCase))
                    || string.Equals(table.Attribute("name"), tableOrRange, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(table.Attribute("displayName"), tableOrRange, StringComparison.OrdinalIgnoreCase))) return part;
            }
            return default;
        }

        /// <summary>
        /// Gets the A1 range covered by a table on this worksheet.
        /// </summary>
        /// <param name="tableName">Table name or display name.</param>
        /// <returns>The table reference, or <c>null</c> when no matching table exists.</returns>
        internal string? GetTableRange(string tableName) {
            if (string.IsNullOrWhiteSpace(tableName)) {
                return null;
            }

            if (DeferredEntry is { } entry && _excelDocument.TryGetDeferredTableParts(entry) is { } tables) {
                return tables.Find(table => table.Matches(tableName))?.Reference;
            }

            // A table part keeps its reference whether or not deferred rows have been written, so only a table that
            // does not exist yet waits for them; reading the range then leaves the direct-save rows in place.
            return _excelDocument.ExecuteReadWithoutMaterializing(() => GetTableRangeWithoutMaterializing(tableName))
                ?? _excelDocument.ExecuteReadAfterMaterializing(() => GetTableRangeWithoutMaterializing(tableName));
        }

        private string? GetTableRangeWithoutMaterializing(string tableName) =>
            FindTablePartByRangeNameOrDisplayName(tableName, matchRange: false).Root.Attribute("ref");

        #pragma warning disable RS0026 // Only the header argument name changed. Optional overloads and defaults are unchanged.
        /// <summary>
        /// Adds an Excel table to the worksheet over the specified range with optional AutoFilter and name validation behavior.
        /// </summary>
        /// <param name="range">Cell range (e.g. "A1:B3") defining the table area.</param>
        /// <param name="hasHeaderRow">Indicates whether the first row is a header row.</param>
        /// <param name="name">Name of the table. If empty, a default name is used.
        /// Examples: "My Table" becomes "My_Table"; "123Report" becomes "_123Report"; spaces and invalid characters are replaced with underscores.
        /// If a name already exists in this workbook, a numeric suffix is appended (e.g., "Table", "Table2").</param>
        /// <param name="style">Table style to apply.</param>
        /// <param name="includeAutoFilter">Whether to include AutoFilter dropdowns in the table headers.</param>
        /// <param name="validationMode">Controls how invalid table names are handled:
        /// <see cref="ExcelTableNameValidationMode.Sanitize"/> (default) replaces invalid characters and adjusts the name;
        /// <see cref="ExcelTableNameValidationMode.Strict"/> throws descriptive exceptions for invalid names.</param>
        /// <remarks>
        /// Smart AutoFilter handling:
        /// - If includeAutoFilter is true and a worksheet-level AutoFilter exists on the same range, it's moved to the table (preserving any filter criteria).
        /// - If includeAutoFilter is false and a worksheet-level AutoFilter exists, it's removed (Excel doesn't allow both worksheet AutoFilter and a table on the same range).
        /// - Order doesn't matter — the final state will be consistent regardless of operation order.
        /// </remarks>
        [PowerForge.Fluent.FluentScope]
        public ExcelTable AddTable(string range, bool hasHeaderRow = true, string? name = null, ExcelTableStyle style = ExcelTableStyle.TableStyleMedium2, bool includeAutoFilter = true, ExcelTableNameValidationMode validationMode = ExcelTableNameValidationMode.Sanitize) {
            bool applyDefaults = !_excelDocument.UsesDirectPackageWriter;
            var table = new ExcelTable(this, AddTableCore(range, hasHeaderRow, name ?? "Table", style, includeAutoFilter, validationMode, ensureRangeCellsExist: true));
            if (applyDefaults) ApplyNewTableDefaults(range, hasHeaderRow);
            return table;
        }
        #pragma warning restore RS0026

        private void ApplyNewTableDefaults(string range, bool hasHeaderRow) {
            // Defaults also edit the shared workbook DOM (including print-title names).
            // Use the same write lock as table creation when callers add tables concurrently.
            WriteLock(() => {
                if (hasHeaderRow) AlignNumericTableHeaders(range);
                ApplyTablePrintDefaults(hasHeaderRow && ExcelA1.TryParseRange(range, out int headerRow, out _, out _, out _) ? headerRow : 0);
            });
        }

        /// <summary>
        /// Right-aligns the header over a column of numbers so the label sits above the
        /// right-aligned values. Headers with an explicit alignment keep it.
        /// </summary>
        private void AlignNumericTableHeaders(string range) {
            if (!ExcelA1.TryParseRange(range, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn) || lastRow <= firstRow) return;
            int lastSampledRow = Math.Min(lastRow, firstRow + 1000);
            var numericColumns = new List<int>();
            Locking.ExecuteRead(_excelDocument.EnsureLock(), () => {
                for (int column = firstColumn; column <= lastColumn; column++) {
                    bool sawNumber = false;
                    bool onlyNumbers = true;
                    for (int row = firstRow + 1; row <= lastSampledRow && onlyNumbers; row++) {
                        bool? numeric = IsNumericTableCell(row, column);
                        if (!numeric.HasValue) continue;
                        sawNumber |= numeric.Value;
                        onlyNumbers &= numeric.Value;
                    }

                    if (sawNumber && onlyNumbers) numericColumns.Add(column);
                }
            });

            foreach (int column in numericColumns) {
                if (!HasHorizontalAlignment(firstRow, column)) {
                    CellAlign(firstRow, column, ExcelHorizontalAlignment.Right);
                }
            }
        }


        internal string AddTableAndGetName(string range, bool hasHeaderRow, string name, ExcelTableStyle style, bool includeAutoFilter, ExcelTableNameValidationMode validationMode = ExcelTableNameValidationMode.Sanitize, bool ensureRangeCellsExist = true, IReadOnlyList<string>? headerNames = null, bool deferPartSave = false, bool skipExistingTableScan = false) {
            return AddTableCore(range, hasHeaderRow, name, style, includeAutoFilter, validationMode, ensureRangeCellsExist, headerNames, deferPartSave, skipExistingTableScan);
        }

        private string AddTableCore(string range, bool hasHeaderRow, string name, ExcelTableStyle style, bool includeAutoFilter, ExcelTableNameValidationMode validationMode = ExcelTableNameValidationMode.Sanitize, bool ensureRangeCellsExist = true, IReadOnlyList<string>? headerNames = null, bool deferPartSave = false, bool skipExistingTableScan = false) {
            if (string.IsNullOrEmpty(range)) {
                throw new ArgumentNullException(nameof(range));
            }

            string resolvedName = string.Empty;
            WriteLock(() => {
                // Recorded values may reach the cell buffer only when the package opens, so it opens before the buffer is read.
                _excelDocument.OpenDeferredPackageBeforeReadingRecordedChanges();
                IReadOnlyList<string>? pendingHeaders = null;
                bool pendingTable = hasHeaderRow && TryGetPendingTableHeaders(range, out pendingHeaders);
                if (_excelDocument.HasPendingDirectCellValues && !pendingTable) {
                    MaterializeDeferredDataSetImportIfNeeded();
                } else if (pendingTable) {
                    ensureRangeCellsExist = false;
                    headerNames ??= pendingHeaders;
                }

                if (_excelDocument.ShouldMaterializeDeferredDirectTabularSaveCandidateForTable(this, range, hasHeaderRow)) {
                    _excelDocument.MaterializeDeferredDataSetImport();
                }

                if (!ExcelA1.TryParseStrictRange(range, out int startRowIndex, out int startColumnIndex, out int endRowIndex, out int endColumnIndex)) {
                    throw new ArgumentException("Invalid range format", nameof(range));
                }

                if (startColumnIndex > endColumnIndex || startRowIndex > endRowIndex) {
                    throw new ArgumentException($"Invalid range '{range}'. The start cell must be the top-left cell and the end cell must be the bottom-right cell.", nameof(range));
                }

                uint columnsCount = (uint)(endColumnIndex - startColumnIndex + 1);
                bool canUseDirectCandidateRange = _excelDocument.TryGetDirectTabularSaveCandidateHeaders(
                    this,
                    range,
                    hasHeaderRow,
                    out IReadOnlyList<string>? directCandidateHeaders);
                if (canUseDirectCandidateRange) {
                    ensureRangeCellsExist = false;
                    skipExistingTableScan = true;
                    if (hasHeaderRow) headerNames ??= directCandidateHeaders;
                }

                bool? indexedOverlap = skipExistingTableScan ? false
                    : GetCurrentTableLayout()?.Overlaps(startRowIndex, startColumnIndex, endRowIndex, endColumnIndex);
                if (indexedOverlap == true) {
                    throw new InvalidOperationException("The specified range overlaps with an existing table.");
                }
                ExcelPartRef worksheetPart = ExcelPartRef.WorksheetForMetadata(this);
                if (indexedOverlap == null) {
                    foreach (ExcelPartRef existingPart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                        string? existingRange = existingPart.Root.Attribute("ref");
                        if (string.IsNullOrEmpty(existingRange)) continue;
                        if (!ExcelA1.TryParseStrictRange(existingRange!, out int existingStartRow, out int existingStartColumn, out int existingEndRow, out int existingEndColumn)) continue;

                        bool overlaps = startColumnIndex <= existingEndColumn &&
                                        endColumnIndex >= existingStartColumn &&
                                        startRowIndex <= existingEndRow &&
                                        endRowIndex >= existingStartRow;
                        if (overlaps) {
                            throw new InvalidOperationException("The specified range overlaps with an existing table.");
                        }
                    }
                }

                if (ensureRangeCellsExist) {
                    EnsureRangeCellsExist(startRowIndex, endRowIndex, startColumnIndex, endColumnIndex);
                }

                var swScan = System.Diagnostics.Stopwatch.StartNew();
                uint tableId = _excelDocument.AllocateTableId();
                swScan.Stop();
                EffectiveExecution.ReportTiming("AddTable.ScanExistingIds", swScan.Elapsed);

                // Create the table part with a conventional relationship id (rIdN) to avoid Excel rewriting
                string relId = NextTableRelationshipId(worksheetPart);
                ExcelPartRef tableDefinitionPart = worksheetPart.AddNewPart(ExcelPartKind.Table, relId);

                if (string.IsNullOrWhiteSpace(name)) {
                    name = $"Table{tableId}";
                }
                name = EnsureValidUniqueTableName(name, validationMode);
                if (string.IsNullOrWhiteSpace(name)) {
                    throw new InvalidOperationException("Table name cannot be empty after validation.");
                }
                resolvedName = name;
                // Reserve the final name in the workbook-level cache for fast uniqueness checks
                _excelDocument.ReserveTableName(name);

                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlTree tableTree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), spreadsheet, "table");
                var table = new OfficeXmlNode(tableTree, tableTree.Root);
                table.SetUInt32Attribute("id", tableId);
                table.SetAttribute("name", name);
                table.SetAttribute("displayName", name);
                table.SetAttribute("ref", range);
                table.SetUInt32Attribute("headerRowCount", hasHeaderRow ? 1U : 0U);
                table.SetBooleanAttribute("totalsRowShown", false);

                OfficeXmlNode tableColumns = table.CreateElement(spreadsheet, "tableColumns");
                tableColumns.SetUInt32Attribute("count", columnsCount);
                if (!TryAppendProvidedTableColumns(tableColumns, headerNames, columnsCount)) {
                    var usedHeaders = new System.Collections.Generic.HashSet<string>(System.StringComparer.OrdinalIgnoreCase);
                    for (uint i = 0; i < columnsCount; i++) {
                        string baseName = $"Column{i + 1}";
                        string headerValue = string.Empty;
                        bool headerCellIsSharedString = false;
                        bool headerValueProvided = false;
                        // If the table has headers, try to get the actual header value
                        if (headerNames != null && i < headerNames.Count) {
                            headerValueProvided = true;
                            headerValue = headerNames[(int)i] ?? string.Empty;
                            if (!string.IsNullOrWhiteSpace(headerValue)) {
                                baseName = headerValue;
                            }
                        } else if (hasHeaderRow && startRowIndex > 0) {
                            var headerCell = GetCell(startRowIndex, startColumnIndex + (int)i);
                            if (headerCell != null) {
                                headerCellIsSharedString = headerCell.ValueType == ExcelCellValueType.SharedString;
                                headerValue = GetCellText(headerCell);
                                if (!string.IsNullOrWhiteSpace(headerValue)) {
                                    baseName = headerValue;
                                }
                            }
                        }
                        string candidate = baseName;
                        int suffix = 2;
                        while (!usedHeaders.Add(candidate)) {
                            candidate = $"{baseName} ({suffix++})";
                        }
                        AppendTableColumnMarkup(tableColumns, i + 1, candidate);

                        bool shouldRewriteHeader = headerValueProvided
                            ? !string.Equals(headerValue, candidate, System.StringComparison.Ordinal)
                            : (!headerCellIsSharedString || !string.Equals(headerValue, candidate, System.StringComparison.Ordinal));
                        if (hasHeaderRow && shouldRewriteHeader) {
                            using var preserveDirectCandidate = _excelDocument.PreserveDirectDataSetSaveCandidateDuringDirtyMarks();
                            CellValueCore(startRowIndex, startColumnIndex + (int)i, candidate);
                        }
                    }
                }

                OfficeXmlNode worksheet = WorksheetMetadataRoot;
                OfficeXmlNode worksheetFilter = SelectedWorksheetMetadataChildren(worksheet, "autoFilter").FirstOrDefault();
                bool migrateFilter = worksheetFilter.Attribute("ref") == range;
                if (includeAutoFilter && hasHeaderRow) {
                    OfficeXmlNode tableFilter = migrateFilter
                        ? worksheetFilter.Clone(preserveMarkup: true)
                        : table.CreateElement(spreadsheet, "autoFilter");
                    tableFilter.SetAttribute("ref", range);
                    table.Append(tableFilter);
                }
                if (migrateFilter) worksheetFilter.Remove();

                table.Append(tableColumns);
                OfficeXmlNode styleInfo = table.Append(table.CreateElement(spreadsheet, "tableStyleInfo"));
                if (style != ExcelTableStyle.None) styleInfo.SetAttribute("name", style.ToString());
                styleInfo.SetBooleanAttribute("showFirstColumn", false);
                styleInfo.SetBooleanAttribute("showLastColumn", false);
                styleInfo.SetBooleanAttribute("showRowStripes", true);
                styleInfo.SetBooleanAttribute("showColumnStripes", false);

                // Keep the existing table index current for the next cell write.
                TableHeaderIndex? layout = GetCurrentTableLayout();
                _excelDocument.InvalidateTableLayouts();
                OfficeXmlNode attachedTable = tableDefinitionPart.SetTableRoot(table);

                OfficeXmlNode tableParts = SelectedWorksheetMetadataChildren(worksheet, "tableParts").FirstOrDefault();
                if (tableParts.IsNone) tableParts = worksheet.Append(worksheet.CreateElement(spreadsheet, "tableParts"));
                bool hasPart = layout?.ContainsTablePart(relId)
                    ?? SelectedWorksheetMetadataChildren(tableParts, "tablePart")
                        .Any(part => part.Attribute(OfficeXmlNamespaces.Relationships, "id") == relId);
                uint tablePartCount = ReadLayoutUInt32(tableParts, "count")
                    ?? (uint)SelectedWorksheetMetadataChildren(tableParts, "tablePart").Count();
                if (!hasPart) {
                    OfficeXmlNode tablePart = tableParts.Append(tableParts.CreateElement(spreadsheet, "tablePart"));
                    tablePart.SetAttribute(OfficeXmlNamespaces.Relationships, "id", relId);
                    tablePartCount++;
                }
                tableParts.SetUInt32Attribute("count", tablePartCount);
                layout?.Append(attachedTable, relId, _excelDocument.TableLayoutEpoch, tableParts);

                bool promotedDirectSaveCandidate = _excelDocument.TryPromoteDirectTabularSaveCandidateToTable(
                    this,
                    range,
                    resolvedName,
                    hasHeaderRow,
                    style,
                    includeAutoFilter,
                    tableColumns.Children(spreadsheet, "tableColumn").ToList().Select(column => Utilities.ExcelSanitizer.DecodeXString(column.Attribute("name") ?? string.Empty)).ToArray());

                if (deferPartSave) {
                    if (promotedDirectSaveCandidate) {
                        _excelDocument.PreserveDirectDataSetSaveCandidateForNextDirtyMark();
                    }

                    MarkRequiresSavePreparation();
                } else {
                    if (promotedDirectSaveCandidate) {
                        _excelDocument.PreserveDirectDataSetSaveCandidateForNextDirtyMark();
                        _excelDocument.MarkPackageDirty();
                        _excelDocument.PreserveDirectDataSetSaveCandidateForNextDirtyMark();
                    }

                }
                DeferPartSave(tableDefinitionPart);
            });

            return resolvedName;
        }

        /// <summary>
        /// Finds the lowest rId# no worksheet relationship uses. Tables added one after another take the next number,
        /// so the scan of every relationship runs again only when that number is already taken. Ids freed by removed
        /// parts are reused after the next scan.
        /// </summary>
        private string NextTableRelationshipId(ExcelPartRef worksheetPart) {
            WorksheetPersistenceState state = Persistence;
            if (state.NextTableRelationshipNumber > 0) {
                string hinted = "rId" + state.NextTableRelationshipNumber.ToString(System.Globalization.CultureInfo.InvariantCulture);
                if (worksheetPart.GetPartById(hinted).IsNone) {
                    state.NextTableRelationshipNumber++;
                    return hinted;
                }
            }

            var existing = new System.Collections.Generic.HashSet<string>(System.StringComparer.Ordinal);
            foreach (var (relationshipId, _) in worksheetPart.Parts) existing.Add(relationshipId);
            int n = 1;
            string id;
            do { id = "rId" + n++; } while (existing.Contains(id));
            state.NextTableRelationshipNumber = n;
            return id;
        }

        private static bool TryAppendProvidedTableColumns(OfficeXmlNode tableColumns, IReadOnlyList<string>? headerNames, uint columnsCount) {
            int count = checked((int)columnsCount);
            if (count > ProvidedHeaderTableColumnFastPathLimit || headerNames == null || headerNames.Count < count) {
                return false;
            }

            for (int i = 0; i < count; i++) {
                string? headerName = headerNames[i];
                if (string.IsNullOrWhiteSpace(headerName)) {
                    return false;
                }

                for (int j = 0; j < i; j++) {
                    if (string.Equals(headerName, headerNames[j], StringComparison.OrdinalIgnoreCase)) {
                        return false;
                    }
                }
            }

            for (uint i = 0; i < columnsCount; i++) {
                AppendTableColumnMarkup(tableColumns, i + 1, headerNames[(int)i]);
            }

            return true;
        }

        private static void AppendTableColumnMarkup(OfficeXmlNode tableColumns, uint id, string name) {
            OfficeXmlNode column = tableColumns.Append(tableColumns.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "tableColumn"));
            column.SetUInt32Attribute("id", id);
            column.SetAttribute("name", Utilities.ExcelSanitizer.EncodeTableColumnName(name));
        }

        /// <summary>
        /// Ensures a valid and unique table name according to OfficeIMO rules.
        /// Rules:
        /// - Allowed characters: letters, digits, underscore; spaces become underscores.
        /// - Names cannot start with a digit; an underscore is prefixed if necessary.
        /// - Names cannot read as a cell in A1 or R1C1 notation, including bare R and C; an underscore is prefixed.
        /// - Names are scoped per workbook and checked case-insensitively.
        /// - When <paramref name="mode"/> is <see cref="ExcelTableNameValidationMode.Strict"/>, throws for invalid input.
        /// Examples:
        /// - "My Table" ⇒ "My_Table"
        /// - "Sales#2025" ⇒ "Sales_2025"
        /// - "123Report" ⇒ "_123Report"
        /// - "Q1" ⇒ "_Q1"
        /// - If "Table" already exists, next becomes "Table2" ("Table3", ...)
        /// </summary>
        private string EnsureValidUniqueTableName(string name, ExcelTableNameValidationMode mode) {
            const int MaxLen = 255; // Excel UI limit; conservative

            if (string.IsNullOrWhiteSpace(name)) {
                if (mode == ExcelTableNameValidationMode.Strict)
                    throw new ArgumentException("Table name cannot be null, empty, or whitespace.", nameof(name));
                name = "Table";
            }

            // Sanitize characters
            bool changed = false;
            var sanitized = new System.Text.StringBuilder(name.Length);
            foreach (char ch in name) {
                if (char.IsLetterOrDigit(ch) || ch == '_') {
                    sanitized.Append(ch);
                } else if (char.IsWhiteSpace(ch)) {
                    sanitized.Append('_');
                    changed = true;
                } else {
                    sanitized.Append('_');
                    changed = true;
                }
            }
            if (sanitized.Length == 0) {
                if (mode == ExcelTableNameValidationMode.Strict)
                    throw new ArgumentException("Table name must contain at least one letter, digit or underscore.", nameof(name));
                sanitized.Append("Table");
                changed = true;
            }
            if (char.IsDigit(sanitized[0])) {
                if (mode == ExcelTableNameValidationMode.Strict)
                    throw new ArgumentException("Table name cannot start with a digit.", nameof(name));
                sanitized.Insert(0, '_');
                changed = true;
            }
            if (ExcelA1.IsCellReferenceName(sanitized.ToString())) {
                if (mode == ExcelTableNameValidationMode.Strict)
                    throw new ArgumentException("Table name cannot be a cell reference in A1 or R1C1 notation.", nameof(name));
                sanitized.Insert(0, '_');
                changed = true;
            }

            // If any character required sanitation, and in strict mode, throw
            if (mode == ExcelTableNameValidationMode.Strict && changed)
                throw new ArgumentException("Table name contains invalid characters or spaces. Allowed: letters, digits, and underscore.", nameof(name));

            // Trim to max length
            if (sanitized.Length > MaxLen) {
                if (mode == ExcelTableNameValidationMode.Strict)
                    throw new ArgumentException($"Table name exceeds maximum length of {MaxLen} characters.", nameof(name));
                sanitized.Length = MaxLen;
                changed = true;
            }

            string baseName = sanitized.ToString();

            // Use workbook-level cache for efficiency
            var used = _excelDocument.GetOrInitTableNameCache();
            if (!used.Contains(baseName)) return baseName;

            // Add numeric suffix until unique; trim if needed to fit
            int i = 2;
            while (true) {
                string suffix = i.ToString(System.Globalization.CultureInfo.InvariantCulture);
                int maxBase = Math.Max(1, MaxLen - suffix.Length);
                string trimmedBase = baseName.Length > maxBase ? baseName.Substring(0, maxBase) : baseName;
                string candidate = trimmedBase + suffix;
                if (ExcelA1.IsCellReferenceName(candidate)) candidate = "_" + candidate;
                if (!used.Contains(candidate)) return candidate;
                i++;
            }
        }

        private void EnsureRangeCellsExist(int startRowIndex, int endRowIndex, int startColumnIndex, int endColumnIndex) {
            var sheetData = GetOrCreateSheetData();

            if (RangeCellsAlreadyExistAsContiguousRows(sheetData, startRowIndex, endRowIndex, startColumnIndex, endColumnIndex)) {
                return;
            }

            var rows = sheetData.Rows
                .Where(r => r.RowIndex != null)
                .ToDictionary(r => (int)r.RowIndex!.Value);

            int columnCount = endColumnIndex - startColumnIndex + 1;
            bool useBitMask = columnCount <= 64;
            ulong fullMask = columnCount == 64 ? ulong.MaxValue : (1UL << columnCount) - 1UL;

            for (int rowIndex = startRowIndex; rowIndex <= endRowIndex; rowIndex++) {
                if (!rows.TryGetValue(rowIndex, out ExcelGridRow? row)) {
                    row = GetOrCreateRowElement(sheetData, rowIndex);
                    rows[rowIndex] = row;
                }

                NormalizeReadRuleRow(row);
                if (HasOnlyStoredCells(row)) {
                    for (int columnIndex = startColumnIndex; columnIndex <= endColumnIndex; columnIndex++) {
                        if (row.FindStoredCell(columnIndex) < 0) GetCell(rowIndex, columnIndex);
                    }
                    continue;
                }
                if (useBitMask) {
                    ulong existingMask = 0UL;
                    foreach (var cell in row.Cells()) {
                        var cellReference = cell.Reference;
                        if (string.IsNullOrEmpty(cellReference)) {
                            continue;
                        }

                        int columnIndex = GetColumnIndex(cellReference!);
                        if (columnIndex < startColumnIndex || columnIndex > endColumnIndex) {
                            continue;
                        }

                        existingMask |= 1UL << (columnIndex - startColumnIndex);
                        if (existingMask == fullMask) {
                            break;
                        }
                    }

                    if (existingMask == fullMask) {
                        continue;
                    }

                    for (int offset = 0; offset < columnCount; offset++) {
                        if ((existingMask & (1UL << offset)) == 0UL) {
                            GetCell(rowIndex, startColumnIndex + offset);
                        }
                    }

                    continue;
                }

                var existingColumns = new HashSet<int>();
                foreach (var cell in row.Cells()) {
                    var cellReference = cell.Reference;
                    if (!string.IsNullOrEmpty(cellReference)) {
                        existingColumns.Add(GetColumnIndex(cellReference!));
                    }
                }

                for (int columnIndex = startColumnIndex; columnIndex <= endColumnIndex; columnIndex++) {
                    if (!existingColumns.Contains(columnIndex)) {
                        GetCell(rowIndex, columnIndex);
                    }
                }
            }
        }

        private static bool RangeCellsAlreadyExistAsContiguousRows(ExcelWorksheetGrid sheetData, int startRowIndex, int endRowIndex, int startColumnIndex, int endColumnIndex) {
            int expectedRow = startRowIndex;
            int expectedColumnCount = endColumnIndex - startColumnIndex + 1;

            foreach (var row in sheetData.Rows) {
                if (row.RowIndex == null) {
                    continue;
                }

                int rowIndex = (int)row.RowIndex.Value;
                if (rowIndex < startRowIndex) {
                    continue;
                }

                if (rowIndex > endRowIndex) {
                    break;
                }

                if (rowIndex != expectedRow || !RowHasExactContiguousCells(row, startColumnIndex, endColumnIndex, expectedColumnCount)) {
                    return false;
                }

                expectedRow++;
            }

            return expectedRow > endRowIndex;
        }

        /// <summary>True for a row whose cells are all stored values in column order, which can be read without giving them markup.</summary>
        private static bool HasOnlyStoredCells(ExcelGridRow row) =>
            row.CompactCount > 0 && row.HasOrderedCells && !row.HasStoredFormulas && row.MarkupCellsBesideStoredFormulas.Count == 0;

        private static bool RowHasExactContiguousCells(ExcelGridRow row, int startColumnIndex, int endColumnIndex, int expectedColumnCount) {
            int expectedColumn = startColumnIndex;
            int cellCount = 0;
            NormalizeReadRuleRow(row);

            if (HasOnlyStoredCells(row)) {
                // Stored cells are in column order without repeats, so the first and last ones place the rest.
                return row.CompactCount == expectedColumnCount
                    && row.CompactCellAt(0).Column == startColumnIndex
                    && row.CompactCellAt(row.CompactCount - 1).Column == endColumnIndex;
            }

            foreach (var cell in row.Cells()) {
                string? cellReference = cell.Reference;
                if (string.IsNullOrEmpty(cellReference)) {
                    return false;
                }

                if (GetColumnIndex(cellReference!) != expectedColumn) {
                    return false;
                }

                expectedColumn++;
                cellCount++;
                if (cellCount > expectedColumnCount) {
                    return false;
                }
            }

            return cellCount == expectedColumnCount && expectedColumn == endColumnIndex + 1;
        }

    }
}
