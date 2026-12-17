using System.Data;
using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal string InsertTabularRowSourceAsTable(
            IExcelSheetTabularRowSource source,
            int startRow = 1,
            int startColumn = 1,
            bool includeHeaderRow = true,
            string? tableName = null,
            ExcelTableStyle style = ExcelTableStyle.TableStyleMedium2,
            bool includeAutoFilter = true,
            CancellationToken ct = default) {
            string range = InsertTabularRowSourceAsTableForDeferredMaterialization(
                source,
                startRow,
                startColumn,
                includeHeaderRow,
                tableName,
                style,
                includeAutoFilter,
                ct);
            if (!string.IsNullOrEmpty(range)) return range;

            DataTable fallback = MaterializeTabularRowSource(source, ct);
            return InsertDataTableAsTable(
                fallback,
                startRow,
                startColumn,
                includeHeaderRow,
                tableName,
                style,
                includeAutoFilter,
                mode: null,
                ct);
        }

        private static DataTable MaterializeTabularRowSource(
            IExcelSheetTabularRowSource source,
            CancellationToken ct) {
            ct.ThrowIfCancellationRequested();
            var table = new DataTable {
                Locale = CultureInfo.InvariantCulture
            };
            for (int columnIndex = 0; columnIndex < source.ColumnCount; columnIndex++) {
                ct.ThrowIfCancellationRequested();
                // The fallback only transports already-materialized cell values. Object columns preserve
                // those runtime values without forcing every caller-provided schema Type to root public
                // members for trimming. InsertDataTableAsTable still infers cell kinds and date/time styles
                // from each value, matching the direct row-source path.
                table.Columns.Add(source.GetColumnName(columnIndex), typeof(object));
            }

            table.BeginLoadData();
            try {
                for (int rowIndex = 0; rowIndex < source.RowCount; rowIndex++) {
                    ct.ThrowIfCancellationRequested();
                    DataRow row = table.NewRow();
                    for (int columnIndex = 0; columnIndex < source.ColumnCount; columnIndex++) {
                        object? value = source.GetValue(rowIndex, columnIndex);
                        row[columnIndex] = value ?? DBNull.Value;
                    }
                    table.Rows.Add(row);
                }
            } finally {
                table.EndLoadData();
            }
            return table;
        }

        internal string InsertTabularRowSourceAsTableForDeferredMaterialization(
            IExcelSheetTabularRowSource source,
            int startRow = 1,
            int startColumn = 1,
            bool includeHeaderRow = true,
            string? tableName = null,
            ExcelTableStyle style = ExcelTableStyle.TableStyleMedium2,
            bool includeAutoFilter = true,
            CancellationToken ct = default,
            bool preserveMissingValues = true) {
            ArgumentNullException.ThrowIfNull(source);
            ArgumentOutOfRangeException.ThrowIfLessThan(startRow, 1);
            ArgumentOutOfRangeException.ThrowIfLessThan(startColumn, 1);

            int rowsCount = source.RowCount + (includeHeaderRow ? 1 : 0);
            int columnCount = source.ColumnCount;
            if (columnCount == 0 || rowsCount == 0) {
                return string.Empty;
            }

            string startRef = ExcelA1.CellReference(startRow, startColumn);
            string endRef = ExcelA1.CellReference(startRow + rowsCount - 1, startColumn + columnCount - 1);
            string range = startRef + ":" + endRef;

            if (!TryInsertTabularRowSourceForDeferredMaterialization(source, startRow, startColumn, includeHeaderRow, ct, preserveMissingValues)) {
                return string.Empty;
            }

            // Native table columns remain named when their worksheet header row is hidden.
            var headerNames = new string[columnCount];
            for (int i = 0; i < headerNames.Length; i++) {
                headerNames[i] = source.GetColumnName(i);
            }

            AddTableAndGetName(
                range,
                includeHeaderRow,
                tableName ?? string.Empty,
                style,
                includeAutoFilter,
                ensureRangeCellsExist: false,
                headerNames: headerNames,
                deferPartSave: true,
                skipExistingTableScan: true);

            return range;
        }

        /// <summary>
        /// Inserts a DataTable and immediately creates an Excel Table over the written range.
        /// Returns the A1-style range of the created table.
        /// </summary>
        internal string InsertDataTableAsTable(
            DataTable table,
            int startRow = 1,
            int startColumn = 1,
            bool includeHeaderRow = true,
            string? tableName = null,
            ExcelTableStyle style = ExcelTableStyle.TableStyleMedium2,
            bool includeAutoFilter = true,
            ExcelExecutionMode? mode = null,
            CancellationToken ct = default) {
            ArgumentNullException.ThrowIfNull(table);

            int rowsCount = table.Rows.Count + (includeHeaderRow ? 1 : 0);
            if (table.Columns.Count == 0 || rowsCount == 0) {
                return string.Empty;
            }

            int colsCount = table.Columns.Count;
            string startRef = ExcelA1.CellReference(startRow, startColumn);
            string endRef = ExcelA1.CellReference(startRow + rowsCount - 1, startColumn + colsCount - 1);
            string range = startRef + ":" + endRef;

            _excelDocument.MaterializeDeferredDataSetImport(ct);
            bool canRegisterDirectSave = !_excelDocument.IsMaterializingDeferredDataSetImport
                && CanRegisterDirectTabularSaveCandidate(startRow, startColumn, table.Columns.Count);

            if (canRegisterDirectSave) {
                if (TryInsertDataTableAsDeferredDirectSave(
                    table,
                    startRow,
                    startColumn,
                    includeHeaderRow,
                    copyDirectSaveTable: true,
                    createTable: true,
                    tableName,
                    style,
                    includeAutoFilter,
                    eagerValueSnapshot: mode == ExcelExecutionMode.Parallel,
                    ct)) {
                    return range;
                }

                if (mode == ExcelExecutionMode.Parallel) {
                    canRegisterDirectSave = false;
                }
            }

            InsertDataTableCore(
                table,
                startRow,
                startColumn,
                includeHeaderRow,
                mode,
                ct,
                copyDirectSaveTable: true,
                registerDirectSaveCandidate: false);

            string[]? headerNames = includeHeaderRow
                ? table.Columns.Cast<DataColumn>().Select(column => column.ColumnName).ToArray()
                : null;

            // Create the Table with optional AutoFilter and style
            string actualTableName = AddTableAndGetName(range, includeHeaderRow, tableName ?? string.Empty, style, includeAutoFilter, ensureRangeCellsExist: false, headerNames: headerNames, deferPartSave: canRegisterDirectSave, skipExistingTableScan: canRegisterDirectSave);
            if (canRegisterDirectSave) {
                DataTable directSaveTable = includeHeaderRow
                    ? table
                    : CreateHeaderlessDirectSaveTable(table, ct);
                _excelDocument.RegisterDirectTabularSaveCandidate(
                    this,
                    directSaveTable,
                    includeHeaderRow,
                    range,
                    actualTableName,
                    createTable: true,
                    style,
                    includeAutoFilter,
                    autoFit: false,
                    copyTable: includeHeaderRow);
            }

            return range;
        }

        private static DataTable CreateHeaderlessDirectSaveTable(DataTable source, CancellationToken ct = default) {
            ct.ThrowIfCancellationRequested();
            var table = new DataTable(source.TableName) {
                Locale = CultureInfo.InvariantCulture
            };

            for (int i = 0; i < source.Columns.Count; i++) {
                ct.ThrowIfCancellationRequested();
                table.Columns.Add("Column" + (i + 1).ToString(CultureInfo.InvariantCulture), source.Columns[i].DataType);
            }

            table.BeginLoadData();
            try {
                foreach (DataRow sourceRow in source.Rows) {
                    ct.ThrowIfCancellationRequested();
                    var row = table.NewRow();
                    for (int i = 0; i < source.Columns.Count; i++) {
                        ct.ThrowIfCancellationRequested();
                        row[i] = sourceRow.IsNull(i) ? DBNull.Value : sourceRow[i];
                    }

                    table.Rows.Add(row);
                }
            } finally {
                table.EndLoadData();
            }

            return table;
        }

        /// <summary>
        /// Appends rows from a <see cref="DataTable"/> to an existing Excel table and expands the table range.
        /// </summary>
        /// <param name="dataTable">Source DataTable containing rows to append.</param>
        /// <param name="tableName">Existing table name or display name.</param>
        /// <param name="matchColumnsByHeader">When true, DataTable columns are matched to table columns by header text. When false, columns are appended by position.</param>
        /// <param name="mode">Optional execution mode override.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>The updated A1 range of the table.</returns>
        /// <exception cref="ArgumentNullException">Thrown when <paramref name="dataTable"/> or <paramref name="tableName"/> is null.</exception>
        /// <exception cref="ArgumentException">Thrown when the source columns cannot be mapped to the existing table.</exception>
        /// <exception cref="InvalidOperationException">Thrown when the table cannot be found or cannot be safely expanded.</exception>
        public string AppendDataTableToTable(
            DataTable dataTable,
            string tableName,
            bool matchColumnsByHeader = true,
            ExcelExecutionMode? mode = null,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(dataTable);
            ArgumentNullException.ThrowIfNull(tableName);
            ArgumentException.ThrowIfNullOrWhiteSpace(tableName);

            if (!_excelDocument.IsMaterializingDeferredDataSetImport) {
                _excelDocument.MaterializeDeferredDataSetImport(cancellationToken);
            }

            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef tableDefinitionPart = FindTablePartByRangeNameOrDisplayName(tableName, matchRange: false);
            OfficeXmlNode table = tableDefinitionPart.Root;
            if (table.IsNone) {
                throw new InvalidOperationException($"Table '{tableName}' was not found on worksheet '{Name}'.");
            }

            string? currentRange = table.Attribute("ref");
            if (string.IsNullOrWhiteSpace(currentRange) || !ExcelA1.TryParseRange(currentRange!, out int startRow, out int startColumn, out int endRow, out int endColumn)) {
                throw new InvalidOperationException($"Table '{tableName}' does not have a valid range.");
            }

            if (HasActiveTotalsRow(table)) {
                throw new InvalidOperationException($"Table '{tableName}' has a totals row. Appending before totals rows is not supported yet.");
            }

            int tableColumnCount = endColumn - startColumn + 1;
            var tableColumnNames = GetTableColumnNames(table, tableColumnCount);
            if (tableColumnNames.Count != tableColumnCount) {
                throw new InvalidOperationException($"Table '{tableName}' column metadata does not match its range.");
            }

            bool hasHeaderRow = (ReadLayoutUInt32(table, "headerRowCount") ?? 1U) > 0U;
            bool useHeaderMapping = matchColumnsByHeader && ShouldMapAppendColumnsByHeader(tableColumnNames, hasHeaderRow);
            var calculatedColumns = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeXmlNode column in TableColumnsOf(table)) {
                if (column.Child(spreadsheet, "calculatedColumnFormula").Exists) calculatedColumns.Add(Utilities.ExcelSanitizer.DecodeXString(column.Attribute("name") ?? string.Empty));
            }
            DataTable appendTable = BuildAppendDataTable(dataTable, tableColumnNames, useHeaderMapping, calculatedColumns);
            if (appendTable.Rows.Count == 0) {
                return currentRange!;
            }

            int appendStartRow = endRow + 1;
            int appendEndRow = endRow + appendTable.Rows.Count;
            if (appendEndRow > ExcelA1.MaxRows) {
                throw new InvalidOperationException($"Appending {appendTable.Rows.Count} rows would exceed the Excel row limit.");
            }

            EnsureAppendTargetIsEmpty(appendStartRow, appendEndRow, startColumn, endColumn, tableName);

            InsertDataTable(appendTable, appendStartRow, startColumn, includeHeaderRow: false, mode, cancellationToken);

            string updatedRange = ExcelA1.CellReference(startRow, startColumn) + ":" + ExcelA1.CellReference(appendEndRow, endColumn);
            WriteLock(() => {
                _excelDocument.InvalidateTableLayouts();
                table.SetAttribute("ref", updatedRange);
                table.SetAttribute("insertRow", null);
                OfficeXmlNode filter = table.Child(spreadsheet, "autoFilter");
                if (filter.Exists) filter.SetAttribute("ref", updatedRange);
                DeferPartSave(tableDefinitionPart);
            });

            if (calculatedColumns.Count > 0) FillTableCalculatedColumns(table.Attribute("name") ?? tableName, appendStartRow, appendEndRow);
            return updatedRange;
        }

        /// <summary>
        /// Orders the source columns as the table's columns. Matched by header, the source may leave out calculated
        /// columns; their cells stay empty here and receive the column formula once the rows are written.
        /// </summary>
        private static DataTable BuildAppendDataTable(DataTable source, IReadOnlyList<string> tableColumnNames, bool matchColumnsByHeader,
            ISet<string> calculatedColumns) {
            bool omitsOnlyCalculatedColumns = matchColumnsByHeader
                && source.Columns.Count < tableColumnNames.Count
                && source.Columns.Count >= tableColumnNames.Count - calculatedColumns.Count;
            if (source.Columns.Count != tableColumnNames.Count && !omitsOnlyCalculatedColumns) {
                throw new ArgumentException($"Source table has {source.Columns.Count} columns, but the Excel table has {tableColumnNames.Count} columns.", nameof(source));
            }

            if (!matchColumnsByHeader) {
                return source;
            }

            var sourceColumns = new Dictionary<string, int>(source.Columns.Count, StringComparer.OrdinalIgnoreCase);
            foreach (DataColumn column in source.Columns) {
                if (sourceColumns.ContainsKey(column.ColumnName)) {
                    throw new ArgumentException($"Source table contains duplicate column '{column.ColumnName}'.", nameof(source));
                }

                sourceColumns.Add(column.ColumnName, column.Ordinal);
            }

            var orderedColumnIndexes = new int[tableColumnNames.Count];
            var matchedSourceColumns = new bool[source.Columns.Count];
            for (int i = 0; i < tableColumnNames.Count; i++) {
                string tableColumnName = tableColumnNames[i];
                if (!sourceColumns.TryGetValue(tableColumnName, out int sourceColumnIndex)) {
                    if (!calculatedColumns.Contains(tableColumnName)) {
                        throw new ArgumentException($"Source table is missing column '{tableColumnName}'.", nameof(source));
                    }
                    orderedColumnIndexes[i] = -1;
                    continue;
                }

                orderedColumnIndexes[i] = sourceColumnIndex;
                matchedSourceColumns[sourceColumnIndex] = true;
            }

            foreach (DataColumn column in source.Columns) {
                if (!matchedSourceColumns[column.Ordinal]) {
                    throw new ArgumentException($"Source table column '{column.ColumnName}' does not exist in the Excel table.", nameof(source));
                }
            }

            var ordered = new DataTable(source.TableName);
            for (int i = 0; i < orderedColumnIndexes.Length; i++) {
                if (orderedColumnIndexes[i] < 0) {
                    ordered.Columns.Add(tableColumnNames[i], typeof(object));
                    continue;
                }
                DataColumn sourceColumn = source.Columns[orderedColumnIndexes[i]];
                ordered.Columns.Add(sourceColumn.ColumnName, sourceColumn.DataType);
            }

            foreach (DataRow sourceRow in source.Rows) {
                DataRow row = ordered.NewRow();
                for (int i = 0; i < orderedColumnIndexes.Length; i++) {
                    row[i] = orderedColumnIndexes[i] < 0 ? DBNull.Value : sourceRow[orderedColumnIndexes[i]];
                }

                ordered.Rows.Add(row);
            }

            return ordered;
        }

        private static List<string> GetTableColumnNames(OfficeXmlNode table, int capacity) {
            var names = new List<string>(capacity);
            foreach (OfficeXmlNode column in TableColumnsOf(table)) {
                names.Add(Utilities.ExcelSanitizer.DecodeXString(column.Attribute("name") ?? string.Empty));
            }
            return names;
        }

        private static bool ShouldMapAppendColumnsByHeader(IReadOnlyList<string> tableColumnNames, bool hasHeaderRow) =>
            hasHeaderRow || !HasDefaultHeaderlessColumnNames(tableColumnNames);

        private static bool HasDefaultHeaderlessColumnNames(IReadOnlyList<string> tableColumnNames) {
            for (int i = 0; i < tableColumnNames.Count; i++) {
                if (!string.Equals(tableColumnNames[i], "Column" + (i + 1), StringComparison.OrdinalIgnoreCase)) {
                    return false;
                }
            }

            return tableColumnNames.Count > 0;
        }

        private static bool HasActiveTotalsRow(OfficeXmlNode table) {
            uint? totalsRowCount = ReadLayoutUInt32(table, "totalsRowCount");
            return totalsRowCount.HasValue ? totalsRowCount.Value > 0U : ReadLayoutBoolean(table, "totalsRowShown");
        }

        private void EnsureAppendTargetIsEmpty(int startRow, int endRow, int startColumn, int endColumn, string tableName) {
            if (startRow > endRow) {
                return;
            }

            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            foreach (ExcelGridRow row in GetOrCreateSheetData().Rows) {
                uint rawRowIndex = ReadLayoutUInt32(row.Markup, "r") ?? 0U;
                if (rawRowIndex >= startRow && rawRowIndex <= endRow) {
                    int index = row.FindCompactCell(startColumn);
                    if (index < 0) index = ~index;
                    if (index < row.CompactCount && row.CompactCellAt(index).Column <= endColumn) {
                        ThrowOccupiedAppendCell(tableName, (int)rawRowIndex, row.CompactCellAt(index).Column, null);
                    }
                }
                int markupIndex = 0;
                foreach (ExcelGridCell cell in row.MarkupCells) {
                    int ordinalColumnIndex = ++markupIndex + row.CompactsBefore(cell);
                    string? reference = cell.Reference;
                    int rowIndex;
                    int columnIndex;
                    if (!string.IsNullOrEmpty(reference)) {
                        (rowIndex, columnIndex) = ExcelA1.ParseCellRef(reference!);
                    } else {
                        rowIndex = rawRowIndex <= ExcelA1.MaxRows ? (int)rawRowIndex : 0;
                        columnIndex = ordinalColumnIndex;
                    }

                    if (rowIndex < startRow || rowIndex > endRow
                        || columnIndex < startColumn || columnIndex > endColumn) {
                        continue;
                    }

                    ThrowOccupiedAppendCell(tableName, rowIndex, columnIndex, reference);
                }
            }

            EnsureAppendTargetHasNoRangeMetadata(worksheet, startRow, endRow, startColumn, endColumn, tableName);
        }

        private static void ThrowOccupiedAppendCell(string tableName, int row, int column, string? reference) {
            string location = string.IsNullOrEmpty(reference) ? ExcelA1.CellReference(row, column) : reference!;
            throw new InvalidOperationException($"Cannot append to table '{tableName}' because cell {location} already contains worksheet data or formatting.");
        }

        private void EnsureAppendTargetHasNoRangeMetadata(OfficeXmlNode worksheet, int startRow, int endRow, int startColumn, int endColumn, string tableName) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode container in worksheet.Children(spreadsheet, "hyperlinks")) {
                foreach (OfficeXmlNode hyperlink in container.Children(spreadsheet, "hyperlink")) {
                    if (AppendTargetIntersectsReference(hyperlink.Attribute("ref"), startRow, endRow, startColumn, endColumn)) {
                        throw new InvalidOperationException($"Cannot append to table '{tableName}' because the target range contains a hyperlink.");
                    }
                }
            }

            foreach (OfficeXmlNode container in worksheet.Children(spreadsheet, "mergeCells")) {
                foreach (OfficeXmlNode mergeCell in container.Children(spreadsheet, "mergeCell")) {
                    if (AppendTargetIntersectsReference(mergeCell.Attribute("ref"), startRow, endRow, startColumn, endColumn)) {
                        throw new InvalidOperationException($"Cannot append to table '{tableName}' because the target range intersects a merged cell.");
                    }
                }
            }

            foreach ((OfficeXmlNode validation, bool extended) in EnumerateDataValidationRules(worksheet)) {
                if (AppendTargetIntersectsReferences(ReadDataValidationReferences(validation, extended), startRow, endRow, startColumn, endColumn)) {
                    throw new InvalidOperationException($"Cannot append to table '{tableName}' because the target range contains data validation.");
                }
            }

            foreach (OfficeXmlNode formatting in worksheet.Children(spreadsheet, "conditionalFormatting")) {
                if (AppendTargetIntersectsReferences(formatting.Attribute("sqref"), startRow, endRow, startColumn, endColumn)) {
                    throw new InvalidOperationException($"Cannot append to table '{tableName}' because the target range contains conditional formatting.");
                }
            }

            ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(this);
            const string commentsRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments";
            foreach ((_, ExcelPartRef related) in part.Parts) {
                if (related.RelationshipType != commentsRelationship) continue;

                OfficeXmlNode comments = related.Root.Child(spreadsheet, "commentList");
                foreach (OfficeXmlNode comment in comments.Children(spreadsheet, "comment")) {
                    if (AppendTargetIntersectsReference(comment.Attribute("ref"), startRow, endRow, startColumn, endColumn)) {
                        throw new InvalidOperationException($"Cannot append to table '{tableName}' because the target range contains a comment.");
                    }
                }
                break;
            }
        }

        private static bool AppendTargetIntersectsReferences(string? references, int startRow, int endRow, int startColumn, int endColumn) {
            if (string.IsNullOrWhiteSpace(references)) {
                return false;
            }

            string[] tokens = references!.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
            for (int index = 0; index < tokens.Length; index++) {
                if (AppendTargetIntersectsReference(tokens[index], startRow, endRow, startColumn, endColumn)) {
                    return true;
                }
            }

            return false;
        }

        private static bool AppendTargetIntersectsReference(string? reference, int startRow, int endRow, int startColumn, int endColumn) {
            if (string.IsNullOrWhiteSpace(reference)) {
                return false;
            }

            string normalized = reference!.Replace("$", string.Empty).Trim();
            int rangeStartRow;
            int rangeStartColumn;
            int rangeEndRow;
            int rangeEndColumn;
            if (normalized.IndexOf(':') >= 0) {
                if (!ExcelA1.TryParseRange(normalized, out rangeStartRow, out rangeStartColumn, out rangeEndRow, out rangeEndColumn)) {
                    return false;
                }
            } else {
                (rangeStartRow, rangeStartColumn) = ExcelA1.ParseCellRef(normalized);
                rangeEndRow = rangeStartRow;
                rangeEndColumn = rangeStartColumn;
            }

            return rangeStartRow > 0
                && rangeStartColumn > 0
                && rangeStartRow <= endRow
                && rangeEndRow >= startRow
                && rangeStartColumn <= endColumn
                && rangeEndColumn >= startColumn;
        }

    }
}
