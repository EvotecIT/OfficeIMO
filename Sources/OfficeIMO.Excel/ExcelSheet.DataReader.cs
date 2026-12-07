using System.Data;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const int DirectDataReaderSaveCandidateRowLimit = 65536;
        private const int DirectDataReaderInitialRowCapacity = 4096;

        /// <summary>
        /// Streams rows from an <see cref="IDataReader"/> (including provider-owned DbDataReader implementations) into the worksheet and optionally creates an Excel table.
        /// The caller owns the connection, command, query, and provider.
        /// Null and DBNull values remain blank cells; an empty string remains text.
        /// </summary>
        /// <param name="reader">Open data reader positioned before the first row.</param>
        /// <param name="startRow">1-based start row.</param>
        /// <param name="startColumn">1-based start column.</param>
        /// <param name="includeHeaders">Write field names as the first row.</param>
        /// <param name="tableName">Optional Excel table name.</param>
        /// <param name="style">Excel table style to use when <paramref name="createTable"/> is true.</param>
        /// <param name="includeAutoFilter">Include table AutoFilter dropdowns when creating a table.</param>
        /// <param name="createTable">Create an Excel table over the imported range.</param>
        /// <param name="autoFit">Auto-fit imported columns after rows are written.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>A1 range occupied by the imported reader data.</returns>
        public string InsertDataReader(
            IDataReader reader,
            int startRow = 1,
            int startColumn = 1,
            bool includeHeaders = true,
            string? tableName = null,
            ExcelTableStyle style = ExcelTableStyle.TableStyleMedium2,
            bool includeAutoFilter = true,
            bool createTable = true,
            bool autoFit = false,
            CancellationToken cancellationToken = default) =>
            InsertDataReaderWithResult(
                reader,
                startRow,
                startColumn,
                includeHeaders,
                tableName,
                style,
                includeAutoFilter,
                createTable,
                autoFit,
                cancellationToken).Range;

        /// <summary>
        /// Streams rows from an <see cref="IDataReader"/> into the worksheet and returns the occupied range,
        /// actual table name, and imported dimensions.
        /// </summary>
        /// <param name="reader">Open data reader positioned before the first row.</param>
        /// <param name="startRow">1-based start row.</param>
        /// <param name="startColumn">1-based start column.</param>
        /// <param name="includeHeaders">Write field names as the first row.</param>
        /// <param name="tableName">Optional Excel table name.</param>
        /// <param name="style">Excel table style to use when <paramref name="createTable"/> is true.</param>
        /// <param name="includeAutoFilter">Include table AutoFilter dropdowns when creating a table.</param>
        /// <param name="createTable">Create an Excel table over the imported range.</param>
        /// <param name="autoFit">Auto-fit imported columns after rows are written.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>Details of the imported rows and the actual table created by OfficeIMO.</returns>
        public ExcelDataReaderInsertResult InsertDataReaderWithResult(
            IDataReader reader,
            int startRow = 1,
            int startColumn = 1,
            bool includeHeaders = true,
            string? tableName = null,
            ExcelTableStyle style = ExcelTableStyle.TableStyleMedium2,
            bool includeAutoFilter = true,
            bool createTable = true,
            bool autoFit = false,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(reader);
            ArgumentOutOfRangeException.ThrowIfLessThan(startRow, 1);
            ArgumentOutOfRangeException.ThrowIfLessThan(startColumn, 1);
            if (reader.FieldCount < 1) throw new ArgumentException("Data reader must expose at least one field.", nameof(reader));
            cancellationToken.ThrowIfCancellationRequested();

            string[] headers = BuildReaderHeaders(reader);
            Type[] fieldTypes = BuildReaderFieldTypes(reader);
            bool canRegisterDirectSave = !_excelDocument.IsMaterializingDeferredDataSetImport
                && CanRegisterDirectTabularSaveCandidate(startRow, startColumn, headers.Length);

            if (canRegisterDirectSave
                && TryInsertDataReaderAsDeferredDirectSave(
                    reader,
                    headers,
                    fieldTypes,
                    startRow,
                    startColumn,
                    includeHeaders,
                    tableName,
                    style,
                    includeAutoFilter,
                    createTable,
                    autoFit,
                    cancellationToken,
                    out ExcelDataReaderInsertResult deferredResult)) {
                cancellationToken.ThrowIfCancellationRequested();
                return deferredResult;
            }

            _excelDocument.MaterializeDeferredDataSetImport(cancellationToken);

            if (TryInsertDataReaderByAppendingRows(
                    reader,
                    startRow,
                    startColumn,
                    headers,
                    fieldTypes,
                    includeHeaders,
                    canRegisterDirectSave,
                    cancellationToken,
                    out int appendedDataRows,
                    out List<object?[]>? appendedDirectRows)) {
                cancellationToken.ThrowIfCancellationRequested();
                int appendedOccupiedRows = appendedDataRows + (includeHeaders ? 1 : 0);
                if (appendedOccupiedRows == 0) {
                    return new ExcelDataReaderInsertResult(Name, null, string.Empty, 0, headers.Length);
                }

                string appendedRange = ExcelA1.CellReference(startRow, startColumn) + ":" +
                    ExcelA1.CellReference(startRow + appendedOccupiedRows - 1, startColumn + headers.Length - 1);

                string? appendedTableName = null;
                if (createTable) {
                    string[]? headerNames = includeHeaders ? headers : null;
                    appendedTableName = AddTableAndGetName(
                        appendedRange,
                        includeHeaders,
                        tableName ?? string.Empty,
                        style,
                        includeAutoFilter,
                        headerNames: headerNames,
                        ensureRangeCellsExist: false,
                        deferPartSave: canRegisterDirectSave,
                        skipExistingTableScan: canRegisterDirectSave);
                }

                if (autoFit) {
                    AutoFitContiguousColumns(startColumn, headers.Length, ct: cancellationToken);
                }

                RegisterDirectDataReaderSaveCandidateIfPossible(
                    appendedDirectRows,
                    headers,
                    fieldTypes,
                    includeHeaders,
                    appendedRange,
                    appendedTableName,
                    createTable,
                    style,
                    includeAutoFilter,
                    autoFit,
                    canRegisterDirectSave,
                    cancellationToken);

                cancellationToken.ThrowIfCancellationRequested();
                return new ExcelDataReaderInsertResult(Name, appendedTableName, appendedRange, appendedDataRows, headers.Length);
            }

            List<object?[]>? directRows = canRegisterDirectSave ? CreateDirectDataReaderRowBuffer() : null;

            int row = startRow;
            if (includeHeaders) {
                for (int i = 0; i < headers.Length; i++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    CellValue(row, startColumn + i, headers[i]);
                }

                row++;
            }

            int dataRows = 0;
            bool canCancel = cancellationToken.CanBeCanceled;
            bool useBulkRead = CanUseBulkDataReaderValues(reader);
            object?[]? reusableValues = directRows == null ? new object?[headers.Length] : null;
            while (reader.Read()) {
                if (canCancel) {
                    cancellationToken.ThrowIfCancellationRequested();
                }

                object?[] values = directRows != null
                    ? new object?[headers.Length]
                    : reusableValues ??= new object?[headers.Length];
                FillDataReaderValues(reader, values, headers.Length, ref useBulkRead);
                for (int i = 0; i < headers.Length; i++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    object? value = values[i];
                    int column = startColumn + i;
                    CellValue(row, column, value);
                    cancellationToken.ThrowIfCancellationRequested();

                    string? numberFormat = GetReaderNumberFormat(fieldTypes[i], value);
                    if (!string.IsNullOrWhiteSpace(numberFormat)) {
                        FormatCell(row, column, numberFormat!);
                    }
                }

                row++;
                dataRows++;
                if (directRows != null) {
                    if (directRows.Count < DirectDataReaderSaveCandidateRowLimit) {
                        directRows.Add(values);
                    } else {
                        directRows = null;
                    }
                }
            }

            cancellationToken.ThrowIfCancellationRequested();
            int occupiedRows = dataRows + (includeHeaders ? 1 : 0);
            if (occupiedRows == 0) {
                return new ExcelDataReaderInsertResult(Name, null, string.Empty, 0, headers.Length);
            }

            string range = ExcelA1.CellReference(startRow, startColumn) + ":" +
                ExcelA1.CellReference(startRow + occupiedRows - 1, startColumn + headers.Length - 1);

            string? actualTableName = null;
            if (createTable) {
                string[]? headerNames = includeHeaders ? headers : null;
                actualTableName = AddTableAndGetName(range, includeHeaders, tableName ?? string.Empty, style, includeAutoFilter, headerNames: headerNames);
            }

            if (autoFit) {
                AutoFitContiguousColumns(startColumn, headers.Length, ct: cancellationToken);
            }

            RegisterDirectDataReaderSaveCandidateIfPossible(
                directRows,
                headers,
                fieldTypes,
                includeHeaders,
                range,
                actualTableName,
                createTable,
                style,
                includeAutoFilter,
                autoFit,
                canRegisterDirectSave,
                cancellationToken);

            cancellationToken.ThrowIfCancellationRequested();
            return new ExcelDataReaderInsertResult(Name, actualTableName, range, dataRows, headers.Length);
        }

        private bool TryInsertDataReaderAsDeferredDirectSave(
            IDataReader reader,
            IReadOnlyList<string> headers,
            IReadOnlyList<Type> fieldTypes,
            int startRow,
            int startColumn,
            bool includeHeaders,
            string? tableName,
            ExcelTableStyle style,
            bool includeAutoFilter,
            bool createTable,
            bool autoFit,
            CancellationToken ct,
            out ExcelDataReaderInsertResult result) {
            int columnCount = headers.Count;
            var rows = CreateDirectDataReaderRowBuffer();
            bool canCancel = ct.CanBeCanceled;
            bool useBulkRead = CanUseBulkDataReaderValues(reader);
            int headerRowOffset = includeHeaders ? 1 : 0;
            int maxDataRows = ExcelA1.MaxRows - startRow - headerRowOffset + 1;
            if (!canCancel && !useBulkRead && columnCount == 8) {
                while (reader.Read()) {
                    if (rows.Count >= maxDataRows) {
                        throw new InvalidOperationException("Data reader import exceeds the maximum worksheet row count.");
                    }

                    var values = new object?[8];
                    FillEightDataReaderValues(reader, values);
                    rows.Add(values);
                }
            } else {
                while (reader.Read()) {
                    if (canCancel) {
                        ct.ThrowIfCancellationRequested();
                    }

                    if (rows.Count >= maxDataRows) {
                        throw new InvalidOperationException("Data reader import exceeds the maximum worksheet row count.");
                    }

                    var values = new object?[columnCount];
                    FillDataReaderValues(reader, values, columnCount, ref useBulkRead);

                    rows.Add(values);
                }
            }

            ct.ThrowIfCancellationRequested();
            int occupiedRows = rows.Count + (includeHeaders ? 1 : 0);
            if (occupiedRows == 0) {
                result = new ExcelDataReaderInsertResult(Name, null, string.Empty, 0, columnCount);
                return true;
            }

            string range = ExcelA1.CellReference(startRow, startColumn) + ":" +
                ExcelA1.CellReference(startRow + occupiedRows - 1, startColumn + columnCount - 1);

            string[] columnNames = BuildDirectReaderColumnNames(headers, includeHeaders);
            Type[] columnTypes = BuildDirectReaderColumnTypes(fieldTypes);
            if (_excelDocument.RegisterDeferredDirectTabularSaveCandidate(
                this,
                out ExcelDataSetImportResult? deferredResult,
                "ReaderData",
                columnNames,
                columnTypes,
                rows,
                includeHeaders,
                range,
                createTable ? tableName : null,
                createTable,
                style,
                includeAutoFilter,
                autoFit,
                cancellationToken: ct)) {
                result = new ExcelDataReaderInsertResult(
                    deferredResult!.SheetName,
                    deferredResult.TableName,
                    deferredResult.Range,
                    deferredResult.RowCount,
                    deferredResult.ColumnCount);
                return true;
            }

            _excelDocument.MaterializeDeferredDataSetImport(ct);
            string? actualTableName = InsertBufferedDataReaderRows(
                headers,
                fieldTypes,
                rows,
                startRow,
                startColumn,
                includeHeaders,
                tableName,
                style,
                includeAutoFilter,
                createTable,
                autoFit,
                range,
                ct);
            ct.ThrowIfCancellationRequested();
            result = new ExcelDataReaderInsertResult(Name, actualTableName, range, rows.Count, columnCount);
            return true;
        }

        private string? InsertBufferedDataReaderRows(
            IReadOnlyList<string> headers,
            IReadOnlyList<Type> fieldTypes,
            IReadOnlyList<object?[]> rows,
            int startRow,
            int startColumn,
            bool includeHeaders,
            string? tableName,
            ExcelTableStyle style,
            bool includeAutoFilter,
            bool createTable,
            bool autoFit,
            string range,
            CancellationToken ct) {
            ct.ThrowIfCancellationRequested();
            string? actualTableName = null;
            int row = startRow;
            if (includeHeaders) {
                for (int i = 0; i < headers.Count; i++) {
                    ct.ThrowIfCancellationRequested();
                    CellValue(row, startColumn + i, headers[i]);
                }

                row++;
            }

            foreach (object?[] values in rows) {
                ct.ThrowIfCancellationRequested();
                for (int i = 0; i < headers.Count; i++) {
                    ct.ThrowIfCancellationRequested();
                    object? value = values[i];
                    int column = startColumn + i;
                    CellValue(row, column, value);
                    ct.ThrowIfCancellationRequested();

                    string? numberFormat = GetReaderNumberFormat(fieldTypes[i], value);
                    if (!string.IsNullOrWhiteSpace(numberFormat)) {
                        FormatCell(row, column, numberFormat!);
                    }
                }

                row++;
            }

            ct.ThrowIfCancellationRequested();
            if (createTable && range.Length != 0) {
                string[]? headerNames = includeHeaders
                    ? headers is string[] headerArray ? headerArray : headers.ToArray()
                    : null;
                actualTableName = AddTableAndGetName(range, includeHeaders, tableName ?? string.Empty, style, includeAutoFilter, headerNames: headerNames);
            }

            if (autoFit) {
                AutoFitContiguousColumns(startColumn, headers.Count, ct: ct);
            }

            return actualTableName;
        }

        private bool TryInsertDataReaderByAppendingRows(
            IDataReader reader,
            int startRow,
            int startColumn,
            IReadOnlyList<string> headers,
            IReadOnlyList<Type> fieldTypes,
            bool includeHeaders,
            bool collectDirectRows,
            CancellationToken ct,
            out int dataRows,
            out List<object?[]>? directRows) {
            dataRows = 0;
            directRows = collectDirectRows ? CreateDirectDataReaderRowBuffer() : null;

            int columnCount = headers.Count;
            if (columnCount == 0 || startColumn + columnCount - 1 > ExcelA1.MaxColumns) {
                return false;
            }

            bool applied = false;
            int capturedDataRows = 0;
            List<object?[]>? capturedDirectRows = directRows;
            System.Threading.ReaderWriterLockSlim? lck = _excelDocument._lock;
            if (lck == null) {
                try { lck = _excelDocument.EnsureLock(); } catch { lck = null; }
            }

            Locking.ExecuteWrite(lck, () => applied = TryInsertDataReaderByAppendingRowsCore(
                reader,
                startRow,
                startColumn,
                headers,
                fieldTypes,
                includeHeaders,
                collectDirectRows,
                ct,
                out capturedDataRows,
                out capturedDirectRows));

            dataRows = capturedDataRows;
            directRows = capturedDirectRows;
            return applied;
        }

        private bool TryInsertDataReaderByAppendingRowsCore(
            IDataReader reader,
            int startRow,
            int startColumn,
            IReadOnlyList<string> headers,
            IReadOnlyList<Type> fieldTypes,
            bool includeHeaders,
            bool collectDirectRows,
            CancellationToken ct,
            out int dataRows,
            out List<object?[]>? directRows) {
            dataRows = 0;
            directRows = collectDirectRows ? CreateDirectDataReaderRowBuffer() : null;

            var sheetData = GetOrCreateSheetData();
            int minExistingRow = int.MaxValue;
            int minExistingColumn = int.MaxValue;
            int maxExistingRow = 0;
            int maxExistingColumn = 0;
            foreach (var existingRow in sheetData.Rows) {
                if (existingRow.RowIndex == null) {
                    return false;
                }

                int existingRowIndex = checked((int)(existingRow.RowIndex ?? 0U));
                if (existingRowIndex >= startRow) {
                    return false;
                }

                if (existingRowIndex <= 0 || !RowHasCells(existingRow)) {
                    continue;
                }

                NormalizeReadRuleRow(existingRow);

                foreach (var existingCell in existingRow.Cells()) {
                    int existingColumnIndex = 0;
                    string? reference = existingCell.Reference;
                    if (!string.IsNullOrEmpty(reference)) {
                        existingColumnIndex = ExcelA1.ParseColumnIndexFromCellReference(reference!);
                    }

                    if (existingColumnIndex <= 0) {
                        continue;
                    }

                    if (existingRowIndex < minExistingRow) minExistingRow = existingRowIndex;
                    if (existingRowIndex > maxExistingRow) maxExistingRow = existingRowIndex;
                    if (existingColumnIndex < minExistingColumn) minExistingColumn = existingColumnIndex;
                    if (existingColumnIndex > maxExistingColumn) maxExistingColumn = existingColumnIndex;
                }
            }

            int columnCount = headers.Count;
            string[] columnReferencePrefixes = BuildColumnReferencePrefixes(startColumn, columnCount);

            string?[] numberFormats = BuildReaderNumberFormats(fieldTypes);
            var stylePlanner = new StylePlanner();
            bool hasObjectColumn = false;
            foreach (Type fieldType in fieldTypes) {
                if ((Nullable.GetUnderlyingType(fieldType) ?? fieldType) == typeof(object)) {
                    hasObjectColumn = true;
                    break;
                }
            }

            foreach (string? numberFormat in numberFormats) {
                stylePlanner.NoteNumberFormat(numberFormat);
            }

            if (hasObjectColumn) {
                stylePlanner.NoteNumberFormat(DataTableDateTimeNumberFormat);
                stylePlanner.NoteNumberFormat(DataTableTimeSpanNumberFormat);
            }

            stylePlanner.ApplyTo(_excelDocument);
            var styleIndexes = new uint?[numberFormats.Length];
            for (int i = 0; i < numberFormats.Length; i++) {
                if (stylePlanner.TryGetCellFormatIndex(numberFormats[i], out uint styleIndex)) {
                    styleIndexes[i] = styleIndex;
                }
            }

            uint? objectDateTimeStyleIndex = null;
            uint? objectTimeSpanStyleIndex = null;
            if (hasObjectColumn) {
                if (stylePlanner.TryGetCellFormatIndex(DataTableDateTimeNumberFormat, out uint dateTimeStyleIndex)) {
                    objectDateTimeStyleIndex = dateTimeStyleIndex;
                }

                if (stylePlanner.TryGetCellFormatIndex(DataTableTimeSpanNumberFormat, out uint timeSpanStyleIndex)) {
                    objectTimeSpanStyleIndex = timeSpanStyleIndex;
                }
            }

            Dictionary<string, int>? sharedStringIndexes = null;
            bool useDirectStringCells = collectDirectRows && columnCount > 1;
            int rowIndex = startRow;
            int appendedRowCount = 0;
            bool canCancel = ct.CanBeCanceled;
            List<ExcelGridRow> pendingRows = new List<ExcelGridRow>();

            if (includeHeaders) {
                ExcelGridRow headerRow = CreateDataReaderHeaderRow(rowIndex++, columnReferencePrefixes, headers, useDirectStringCells, ref sharedStringIndexes, canCancel, ct);
                pendingRows.Add(headerRow);
                appendedRowCount++;
            }

            bool useBulkRead = CanUseBulkDataReaderValues(reader);
            object?[]? reusableValues = directRows == null ? new object?[columnCount] : null;
            while (reader.Read()) {
                if (canCancel) {
                    ct.ThrowIfCancellationRequested();
                }

                if (rowIndex > ExcelA1.MaxRows) {
                    throw new InvalidOperationException("Data reader import exceeds the maximum worksheet row count.");
                }

                object?[] values = directRows != null
                    ? new object?[columnCount]
                    : reusableValues ??= new object?[columnCount];
                FillDataReaderValues(reader, values, columnCount, ref useBulkRead);

                ExcelGridRow valueRow = canCancel
                    ? CreateDataReaderValueRow(rowIndex++, columnReferencePrefixes, values, styleIndexes, objectDateTimeStyleIndex, objectTimeSpanStyleIndex, useDirectStringCells, ref sharedStringIndexes, canCancel, ct)
                    : CreateDataReaderValueRow(rowIndex++, columnReferencePrefixes, values, styleIndexes, objectDateTimeStyleIndex, objectTimeSpanStyleIndex, useDirectStringCells, ref sharedStringIndexes);
                pendingRows.Add(valueRow);
                appendedRowCount++;
                dataRows++;

                if (directRows != null) {
                    if (directRows.Count < DirectDataReaderSaveCandidateRowLimit) {
                        directRows.Add(values);
                    } else {
                        directRows = null;
                    }
                }
            }

            foreach (var pendingRow in pendingRows) {
                sheetData.Append(pendingRow);
            }

            if (appendedRowCount > 0) {
                ClearHeaderCacheForPreparedAppend();
                int lastRow = startRow + appendedRowCount - 1;
                int lastColumn = startColumn + columnCount - 1;
                int dimensionMinRow = minExistingRow == int.MaxValue ? startRow : Math.Min(minExistingRow, startRow);
                int dimensionMinColumn = minExistingColumn == int.MaxValue ? startColumn : Math.Min(minExistingColumn, startColumn);
                int dimensionMaxRow = Math.Max(maxExistingRow, lastRow);
                int dimensionMaxColumn = Math.Max(maxExistingColumn, lastColumn);
                SetSheetDimensionReference(dimensionMinRow, dimensionMinColumn, dimensionMaxRow, dimensionMaxColumn);
                _requiresSavePreparation = false;
            }

            return true;
        }

        private ExcelGridRow CreateDataReaderHeaderRow(
            int rowIndex,
            string[] columnReferencePrefixes,
            IReadOnlyList<string> headers,
            bool useDirectStringCells,
            ref Dictionary<string, int>? sharedStringIndexes,
            bool canCancel,
            CancellationToken ct) {
            string rowReference = InvariantNumberText.Get(rowIndex);
            var row = new ExcelGridRow { RowIndex = (uint)rowIndex };
            for (int offset = 0; offset < headers.Count; offset++) {
                if (canCancel) {
                    ct.ThrowIfCancellationRequested();
                }

                var (cellValue, cellType) = CoerceDataTableAppendValue(headers[offset], useDirectStringCells, ref sharedStringIndexes);
                AppendTabularCell(row, columnReferencePrefixes[offset] + rowReference, cellValue, cellType);
            }

            return row;
        }

        private ExcelGridRow CreateDataReaderValueRow(
            int rowIndex,
            string[] columnReferencePrefixes,
            IReadOnlyList<object?> values,
            IReadOnlyList<uint?> styleIndexes,
            uint? objectDateTimeStyleIndex,
            uint? objectTimeSpanStyleIndex,
            bool useDirectStringCells,
            ref Dictionary<string, int>? sharedStringIndexes,
            bool canCancel,
            CancellationToken ct) {
            string rowReference = InvariantNumberText.Get(rowIndex);
            bool hasObjectValueStyles = objectDateTimeStyleIndex.HasValue || objectTimeSpanStyleIndex.HasValue;
            var row = new ExcelGridRow { RowIndex = (uint)rowIndex };
            for (int offset = 0; offset < values.Count; offset++) {
                if (canCancel) {
                    ct.ThrowIfCancellationRequested();
                }

                object? value = values[offset];
                var cell = AppendTabularValueCell(row, columnReferencePrefixes[offset] + rowReference, value, TabularAppendColumnKind.General, useDirectStringCells, ref sharedStringIndexes);

                if (offset < styleIndexes.Count && styleIndexes[offset] is uint styleIndex) {
                    cell.StyleIndex = styleIndex;
                } else if (hasObjectValueStyles && TryGetObjectDataTableValueStyleIndex(value, objectDateTimeStyleIndex, objectTimeSpanStyleIndex, out uint objectValueStyleIndex)) {
                    cell.StyleIndex = objectValueStyleIndex;
                }
            }

            return row;
        }

        private ExcelGridRow CreateDataReaderValueRow(
            int rowIndex,
            string[] columnReferencePrefixes,
            IReadOnlyList<object?> values,
            IReadOnlyList<uint?> styleIndexes,
            uint? objectDateTimeStyleIndex,
            uint? objectTimeSpanStyleIndex,
            bool useDirectStringCells,
            ref Dictionary<string, int>? sharedStringIndexes) {
            string rowReference = InvariantNumberText.Get(rowIndex);
            bool hasObjectValueStyles = objectDateTimeStyleIndex.HasValue || objectTimeSpanStyleIndex.HasValue;
            var row = new ExcelGridRow { RowIndex = (uint)rowIndex };
            for (int offset = 0; offset < values.Count; offset++) {
                object? value = values[offset];
                var cell = AppendTabularValueCell(row, columnReferencePrefixes[offset] + rowReference, value, TabularAppendColumnKind.General, useDirectStringCells, ref sharedStringIndexes);

                if (offset < styleIndexes.Count && styleIndexes[offset] is uint styleIndex) {
                    cell.StyleIndex = styleIndex;
                } else if (hasObjectValueStyles && TryGetObjectDataTableValueStyleIndex(value, objectDateTimeStyleIndex, objectTimeSpanStyleIndex, out uint objectValueStyleIndex)) {
                    cell.StyleIndex = objectValueStyleIndex;
                }
            }

            return row;
        }

        private void RegisterDirectDataReaderSaveCandidateIfPossible(
            List<object?[]>? directRows,
            IReadOnlyList<string> headers,
            IReadOnlyList<Type> fieldTypes,
            bool includeHeaders,
            string range,
            string? tableName,
            bool createTable,
            ExcelTableStyle style,
            bool includeAutoFilter,
            bool autoFit,
            bool canRegisterDirectSave,
            CancellationToken ct) {
            ct.ThrowIfCancellationRequested();
            if (!canRegisterDirectSave || directRows == null || range.Length == 0) {
                return;
            }

            string[] columnNames = BuildDirectReaderColumnNames(headers, includeHeaders);
            Type[] columnTypes = BuildDirectReaderColumnTypes(fieldTypes);

            _excelDocument.RegisterDirectTabularSaveCandidate(
                this,
                "ReaderData",
                columnNames,
                columnTypes,
                directRows,
                includeHeaders,
                range,
                tableName,
                createTable,
                style,
                includeAutoFilter,
                autoFit,
                cancellationToken: ct);
        }

        internal static string[] BuildReaderHeaders(IDataReader reader) {
            var headers = new string[reader.FieldCount];
            for (int i = 0; i < reader.FieldCount; i++) {
                string name;
                try {
                    name = reader.GetName(i);
                } catch (Exception) {
                    name = string.Empty;
                }

                if (string.IsNullOrWhiteSpace(name)) {
                    name = "Column" + (i + 1).ToString(CultureInfo.InvariantCulture);
                }

                headers[i] = name;
            }

            EnsureUniqueReaderHeaders(headers);
            return headers;
        }

        private static List<object?[]> CreateDirectDataReaderRowBuffer() => new List<object?[]>(DirectDataReaderInitialRowCapacity);

        internal static bool CanUseBulkDataReaderValues(IDataReader reader) {
            return reader is not DataTableReader;
        }

        internal static void FillDataReaderValues(IDataReader reader, object?[] values, int columnCount, ref bool useBulkRead) {
            int copied = 0;
            if (useBulkRead) {
                try {
                    copied = reader.GetValues((object[])values!);
                } catch (Exception) {
                    useBulkRead = false;
                    copied = 0;
                }

                if (copied > columnCount) {
                    copied = columnCount;
                }

                for (int i = 0; i < copied; i++) {
                    if (values[i] == DBNull.Value) {
                        values[i] = null;
                    }
                }
            }

            if (copied == 0 && columnCount == 8) {
                FillEightDataReaderValues(reader, values);
                return;
            }

            for (int i = copied; i < columnCount; i++) {
                object rawValue = reader.GetValue(i);
                values[i] = rawValue == DBNull.Value ? null : rawValue;
            }
        }

        private static void FillEightDataReaderValues(IDataReader reader, object?[] values) {
            object value0 = reader.GetValue(0);
            object value1 = reader.GetValue(1);
            object value2 = reader.GetValue(2);
            object value3 = reader.GetValue(3);
            object value4 = reader.GetValue(4);
            object value5 = reader.GetValue(5);
            object value6 = reader.GetValue(6);
            object value7 = reader.GetValue(7);

            values[0] = value0 == DBNull.Value ? null : value0;
            values[1] = value1 == DBNull.Value ? null : value1;
            values[2] = value2 == DBNull.Value ? null : value2;
            values[3] = value3 == DBNull.Value ? null : value3;
            values[4] = value4 == DBNull.Value ? null : value4;
            values[5] = value5 == DBNull.Value ? null : value5;
            values[6] = value6 == DBNull.Value ? null : value6;
            values[7] = value7 == DBNull.Value ? null : value7;
        }

        internal static Type[] BuildReaderFieldTypes(IDataReader reader) {
            var types = new Type[reader.FieldCount];
            for (int i = 0; i < reader.FieldCount; i++) {
                try {
                    types[i] = reader.GetFieldType(i) ?? typeof(object);
                } catch (Exception) {
                    types[i] = typeof(object);
                }
            }

            return types;
        }

        internal static string[] BuildDirectReaderColumnNames(IReadOnlyList<string> headers, bool includeHeaders) {
            if (includeHeaders) {
                if (headers is string[] headerArray) {
                    return headerArray;
                }

                return headers.ToArray();
            }

            var columnNames = new string[headers.Count];
            for (int i = 0; i < columnNames.Length; i++) {
                columnNames[i] = "Column" + (i + 1).ToString(CultureInfo.InvariantCulture);
            }

            return columnNames;
        }

        internal static Type[] BuildDirectReaderColumnTypes(IReadOnlyList<Type> fieldTypes) {
            for (int i = 0; i < fieldTypes.Count; i++) {
                Type fieldType = fieldTypes[i];
                Type columnType = fieldType == typeof(DBNull) || fieldType == typeof(void)
                    ? typeof(object)
                    : Nullable.GetUnderlyingType(fieldType) ?? fieldType;
                if (columnType != fieldType) {
                    var columnTypes = new Type[fieldTypes.Count];
                    for (int copyIndex = 0; copyIndex < i; copyIndex++) {
                        columnTypes[copyIndex] = fieldTypes[copyIndex];
                    }

                    columnTypes[i] = columnType;
                    for (int remainingIndex = i + 1; remainingIndex < fieldTypes.Count; remainingIndex++) {
                        fieldType = fieldTypes[remainingIndex];
                        columnTypes[remainingIndex] = fieldType == typeof(DBNull) || fieldType == typeof(void)
                            ? typeof(object)
                            : Nullable.GetUnderlyingType(fieldType) ?? fieldType;
                    }

                    return columnTypes;
                }
            }

            return fieldTypes is Type[] fieldTypeArray
                ? fieldTypeArray
                : fieldTypes.ToArray();
        }

        private static string?[] BuildReaderNumberFormats(IReadOnlyList<Type> fieldTypes) {
            var formats = new string?[fieldTypes.Count];
            for (int i = 0; i < fieldTypes.Count; i++) {
                formats[i] = GetReaderNumberFormat(fieldTypes[i], value: null);
            }

            return formats;
        }

        private static void EnsureUniqueReaderHeaders(IList<string> headers) {
            var seen = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < headers.Count; i++) {
                string baseName = string.IsNullOrWhiteSpace(headers[i])
                    ? "Column" + (i + 1).ToString(CultureInfo.InvariantCulture)
                    : headers[i].Trim();
                if (!seen.TryGetValue(baseName, out int count)) {
                    seen[baseName] = 1;
                    headers[i] = baseName;
                    continue;
                }

                count++;
                seen[baseName] = count;
                headers[i] = baseName + " (" + count.ToString(CultureInfo.InvariantCulture) + ")";
            }
        }

        private static string? GetReaderNumberFormat(Type fieldType, object? value) {
            Type type = Nullable.GetUnderlyingType(fieldType) ?? fieldType;
            if (type == typeof(DateTime) || type == typeof(DateTimeOffset) || value is DateTime || value is DateTimeOffset) {
                return DataTableDateTimeNumberFormat;
            }

            if (type == typeof(TimeSpan) || value is TimeSpan) {
                return DataTableTimeSpanNumberFormat;
            }

#if NET6_0_OR_GREATER
            if (type == typeof(DateOnly) || value is DateOnly) {
                return DataTableDateTimeNumberFormat;
            }

            if (type == typeof(TimeOnly) || value is TimeOnly) {
                return DataTableTimeSpanNumberFormat;
            }
#endif

            return null;
        }
    }
}
