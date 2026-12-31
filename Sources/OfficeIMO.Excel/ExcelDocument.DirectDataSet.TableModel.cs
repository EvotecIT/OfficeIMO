using System.Data;
using System.Globalization;
using System.ComponentModel;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>Exposes the existing typed cells to native writers without reboxing them.</summary>
        internal static ExcelCellValueBuffer? GetBufferedTabularCells(IExcelSheetTabularRowSource source)
            => (source as DirectDataSetTableModel)?.CellValueBuffer;

        /// <summary>Identifies a retained flat snapshot without calling a source value accessor.</summary>
        internal static bool HasFlatTabularSnapshot(IExcelSheetTabularRowSource source)
            => source is DirectDataSetTableModel table && (table.TryGetCellValueRows(out _) || table.TypedCells != null);

        /// <summary>Exposes captured selector values to native writers without boxing them.</summary>
        internal static ExcelTabularCellValues? GetTypedTabularCells(IExcelSheetTabularRowSource source)
            => (source as DirectDataSetTableModel)?.TypedCells;

        private sealed partial class DirectDataSetTableModel : IExcelSheetTabularRowSource {
            private const int MaxAutoFitStringWidthCacheEntriesPerColumn = 1024;
            private const long BufferedDictionaryCellLimit = 500_000;

            private enum AutoFitWidthKind {
                Object,
                String,
                Boolean,
                DateTime,
                DateTimeOffset,
                TimeSpan,
                Double,
                Float,
                Decimal,
                SByte,
                Byte,
                Int16,
                UInt16,
                Int32,
                UInt32,
                Int64,
                UInt64,
#if NET6_0_OR_GREATER
                DateOnly,
                TimeOnly,
#endif
            }

            // Held through a class of its own, because compiling a use of a DataTable field loads System.Data, which a model
            // of other rows does not need.
            private readonly DataTableSource? _source;
            private readonly DirectDataSetColumnModel[]? _columns;
            private readonly int[]? _stringCandidateColumnIndexes;
            private readonly object?[][]? _arrayRows;
            private readonly List<object?[]>? _listRows;
            private readonly IDirectObjectRows? _objectRows;
            private readonly DirectCellValueRows _cellValueRows;
            private readonly bool _hasCellValueRows;
            private readonly ExcelCellValueBuffer? _cellValueBuffer;
            private readonly ExcelTabularCellValues? _typedCells;
            private readonly IReadOnlyList<Dictionary<string, object?>>? _exactDictionaryRows;
            private readonly IReadOnlyList<IReadOnlyDictionary<string, object?>>? _dictionaryRows;
            private readonly IReadOnlyList<System.Collections.IDictionary>? _legacyDictionaryRows;
            private readonly bool _legacyDictionaryExactKeyLookup;
            private string[]? _columnNameArray;

            private sealed class DataTableSource {
                internal DataTableSource(DataTable table) => Table = table;

                internal DataTable Table { get; }

                internal int RowCount => Table.Rows.Count;
            }

            private DirectDataSetTableModel(DataTable sourceTable) {
                _source = new DataTableSource(sourceTable);
                _columns = CreateColumns(sourceTable);
                _stringCandidateColumnIndexes = CreateStringCandidateColumnIndexes(_columns);
            }

            private DirectDataSetTableModel(DataTable sourceTable, DirectDataSetColumnModel[] columns) {
                _source = new DataTableSource(sourceTable);
                _columns = columns;
                _stringCandidateColumnIndexes = CreateStringCandidateColumnIndexes(columns);
            }

            private DirectDataSetTableModel(DirectDataSetColumnModel[] columns, IReadOnlyList<object?[]> rows) {
                _columns = columns;
                _stringCandidateColumnIndexes = CreateStringCandidateColumnIndexes(columns);
                if (rows is object?[][] arrayRows) {
                    _arrayRows = arrayRows;
                } else if (rows is List<object?[]> listRows) {
                    _listRows = listRows;
                } else {
                    var copiedRows = new object?[rows.Count][];
                    for (int i = 0; i < copiedRows.Length; i++) {
                        copiedRows[i] = rows[i];
                    }

                    _arrayRows = copiedRows;
                }
            }

            private DirectDataSetTableModel(DirectDataSetColumnModel[] columns, DirectCellValueRows cellValueRows) {
                _columns = columns;
                _stringCandidateColumnIndexes = CreateStringCandidateColumnIndexes(columns);
                _cellValueRows = cellValueRows;
                _hasCellValueRows = true;
            }

            private DirectDataSetTableModel(DirectDataSetColumnModel[] columns, ExcelCellValueBuffer cellValueBuffer) {
                _columns = columns;
                _stringCandidateColumnIndexes = CreateStringCandidateColumnIndexes(columns);
                _cellValueBuffer = cellValueBuffer;
            }

            private DirectDataSetTableModel(DirectDataSetColumnModel[] columns, ExcelTabularCellValues typedCells) {
                _columns = columns;
                _stringCandidateColumnIndexes = CreateStringCandidateColumnIndexes(columns);
                _typedCells = typedCells;
            }

            private DirectDataSetTableModel(DirectDataSetColumnModel[] columns, IDirectObjectRows objectRows) {
                _columns = columns;
                _stringCandidateColumnIndexes = CreateStringCandidateColumnIndexes(columns);
                _objectRows = objectRows;
            }

            private DirectDataSetTableModel(DirectDataSetColumnModel[] columns, IReadOnlyList<IReadOnlyDictionary<string, object?>> dictionaryRows) {
                _columns = columns;
                _stringCandidateColumnIndexes = CreateStringCandidateColumnIndexes(columns);
                _dictionaryRows = dictionaryRows;
            }

            private DirectDataSetTableModel(DirectDataSetColumnModel[] columns, IReadOnlyList<Dictionary<string, object?>> exactDictionaryRows) {
                _columns = columns;
                _stringCandidateColumnIndexes = CreateStringCandidateColumnIndexes(columns);
                _exactDictionaryRows = exactDictionaryRows;
            }

            private DirectDataSetTableModel(DirectDataSetColumnModel[] columns, IReadOnlyList<System.Collections.IDictionary> legacyDictionaryRows, bool exactKeyLookup = false) {
                _columns = columns;
                _stringCandidateColumnIndexes = CreateStringCandidateColumnIndexes(columns);
                _legacyDictionaryRows = legacyDictionaryRows;
                _legacyDictionaryExactKeyLookup = exactKeyLookup;
            }

            internal static DirectDataSetTableModel Reference(DataTable table) => new DirectDataSetTableModel(table);

            internal static DirectDataSetTableModel FromRows(IReadOnlyList<string> columnNames, IReadOnlyList<Type> columnTypes, IReadOnlyList<object?[]> rows) {
                if (columnNames.Count != columnTypes.Count) {
                    throw new ArgumentException("Column name and type counts must match.", nameof(columnTypes));
                }

                var columns = new DirectDataSetColumnModel[columnNames.Count];
                for (int i = 0; i < columns.Length; i++) {
                    columns[i] = new DirectDataSetColumnModel(columnNames[i], columnTypes[i]);
                }

                return new DirectDataSetTableModel(columns, rows);
            }

            internal static DirectDataSetTableModel FromCellValues(
                IReadOnlyList<string> columnNames,
                IReadOnlyList<Type> columnTypes,
                object?[] values,
                int columnCount,
                int rowCount,
                bool valuesMatchColumnTypes) {
                if (columnNames.Count != columnTypes.Count) {
                    throw new ArgumentException("Column name and type counts must match.", nameof(columnTypes));
                }

                if (columnNames.Count != columnCount) {
                    throw new ArgumentException("Column count must match the column metadata.", nameof(columnCount));
                }

                var columns = new DirectDataSetColumnModel[columnNames.Count];
                for (int i = 0; i < columns.Length; i++) {
                    columns[i] = new DirectDataSetColumnModel(columnNames[i], columnTypes[i]);
                }

                return new DirectDataSetTableModel(columns, new DirectCellValueRows(values, columnCount, rowCount, valuesMatchColumnTypes));
            }

            internal static DirectDataSetTableModel FromTypedCellValues(IReadOnlyList<string> columnNames, IReadOnlyList<Type> columnTypes, ExcelTabularCellValues values) {
                if (columnNames.Count != columnTypes.Count || columnNames.Count != values.ColumnCount) {
                    throw new ArgumentException("Column name, type and value counts must match.", nameof(columnTypes));
                }

                var columns = new DirectDataSetColumnModel[columnNames.Count];
                for (int i = 0; i < columns.Length; i++) {
                    columns[i] = new DirectDataSetColumnModel(columnNames[i], columnTypes[i]);
                }

                return new DirectDataSetTableModel(columns, values);
            }

            internal static DirectDataSetTableModel FromCellValueBuffer(ExcelCellValueBuffer buffer) {
                Type[] columnTypes = buffer.CreateColumnTypes();
                var columns = new DirectDataSetColumnModel[columnTypes.Length];
                for (int i = 0; i < columns.Length; i++) {
                    columns[i] = new DirectDataSetColumnModel("Column" + (i + 1).ToString(CultureInfo.InvariantCulture), columnTypes[i]);
                }

                return new DirectDataSetTableModel(columns, buffer);
            }

            internal static DirectDataSetTableModel FromCallbackRows<T>(
                IReadOnlyList<string> columnNames,
                IReadOnlyList<T> rows,
                Action<ExcelTabularRowWriter, T> writeRow) {
                var columns = new DirectDataSetColumnModel[columnNames.Count];
                for (int i = 0; i < columns.Length; i++) {
                    columns[i] = new DirectDataSetColumnModel(columnNames[i], typeof(object));
                }

                return new DirectDataSetTableModel(columns, new DirectCallbackRows<T>(rows, writeRow));
            }

            internal static DirectDataSetTableModel FromStreamingCallbackRows<T>(
                IReadOnlyList<string> columnNames,
                IEnumerable<T> rows,
                Action<ExcelTabularRowWriter, T> writeRow,
                int maximumRows) {
                var columns = new DirectDataSetColumnModel[columnNames.Count];
                for (int i = 0; i < columns.Length; i++) {
                    columns[i] = new DirectDataSetColumnModel(columnNames[i], typeof(object));
                }

                return new DirectDataSetTableModel(
                    columns,
                    new DirectStreamingObjectRows<T>(rows, writeRow, maximumRows));
            }

            internal static DirectDataSetTableModel FromLegacyDictionaries(IReadOnlyList<string> columnNames, IReadOnlyList<Type> columnTypes, IReadOnlyList<System.Collections.IDictionary> rows) {
                if (columnNames.Count != columnTypes.Count) {
                    throw new ArgumentException("Column name and type counts must match.", nameof(columnTypes));
                }

                var columns = new DirectDataSetColumnModel[columnNames.Count];
                for (int i = 0; i < columns.Length; i++) {
                    columns[i] = new DirectDataSetColumnModel(columnNames[i], columnTypes[i]);
                }

                return new DirectDataSetTableModel(columns, rows, HasCaseInsensitiveDuplicateColumnNames(columnNames));
            }

            internal static DirectDataSetTableModel FromExactDictionaries(IReadOnlyList<string> columnNames, IReadOnlyList<Type> columnTypes, IReadOnlyList<Dictionary<string, object?>> rows) {
                if (columnNames.Count != columnTypes.Count) {
                    throw new ArgumentException("Column name and type counts must match.", nameof(columnTypes));
                }

                var columns = new DirectDataSetColumnModel[columnNames.Count];
                for (int i = 0; i < columns.Length; i++) {
                    columns[i] = new DirectDataSetColumnModel(columnNames[i], columnTypes[i]);
                }

                if (ShouldBufferDictionaryRows(rows.Count, columns.Length)) {
                    return new DirectDataSetTableModel(columns, SnapshotExactDictionaryRows(columnNames, rows));
                }

                return new DirectDataSetTableModel(columns, rows);
            }

            internal static DirectDataSetTableModel FromDictionaries(IReadOnlyList<string> columnNames, IReadOnlyList<Type> columnTypes, IReadOnlyList<IReadOnlyDictionary<string, object?>> rows) {
                if (columnNames.Count != columnTypes.Count) {
                    throw new ArgumentException("Column name and type counts must match.", nameof(columnTypes));
                }

                var columns = new DirectDataSetColumnModel[columnNames.Count];
                for (int i = 0; i < columns.Length; i++) {
                    columns[i] = new DirectDataSetColumnModel(columnNames[i], columnTypes[i]);
                }

                if (ShouldBufferDictionaryRows(rows.Count, columns.Length)) {
                    return new DirectDataSetTableModel(columns, SnapshotDictionaryRows(columnNames, rows));
                }

                return new DirectDataSetTableModel(columns, rows);
            }

            private static bool ShouldBufferDictionaryRows(int rowCount, int columnCount)
                => rowCount > 0
                    && columnCount > 0
                    && (long)rowCount * columnCount <= BufferedDictionaryCellLimit;

            private static object?[][] SnapshotExactDictionaryRows(
                IReadOnlyList<string> columnNames,
                IReadOnlyList<Dictionary<string, object?>> rows) {
                var bufferedRows = new object?[rows.Count][];
                for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
                    Dictionary<string, object?> source = rows[rowIndex];
                    var values = new object?[columnNames.Count];
                    for (int columnIndex = 0; columnIndex < columnNames.Count; columnIndex++) {
                        values[columnIndex] = source.TryGetValue(columnNames[columnIndex], out object? value)
                            ? value
                            : null;
                    }

                    bufferedRows[rowIndex] = values;
                }

                return bufferedRows;
            }

            private static object?[][] SnapshotDictionaryRows(
                IReadOnlyList<string> columnNames,
                IReadOnlyList<IReadOnlyDictionary<string, object?>> rows) {
                var bufferedRows = new object?[rows.Count][];
                for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
                    IReadOnlyDictionary<string, object?> source = rows[rowIndex];
                    var values = new object?[columnNames.Count];
                    for (int columnIndex = 0; columnIndex < columnNames.Count; columnIndex++) {
                        values[columnIndex] = source.TryGetValue(columnNames[columnIndex], out object? value)
                            ? value
                            : null;
                    }

                    bufferedRows[rowIndex] = values;
                }

                return bufferedRows;
            }

            internal DirectDataSetTableModel WithColumnNames(IReadOnlyList<string> columnNames) {
                if (columnNames.Count != ColumnCount) throw new ArgumentException("Column name count must match the data model.", nameof(columnNames));
                bool unchanged = true;
                for (int index = 0; index < ColumnCount; index++) {
                    if (!string.Equals(GetColumnName(index), columnNames[index], StringComparison.Ordinal)) unchanged = false;
                }
                if (unchanged) return this;
                var columns = new DirectDataSetColumnModel[ColumnCount];
                for (int i = 0; i < columns.Length; i++) {
                    columns[i] = new DirectDataSetColumnModel(columnNames[i], GetColumnType(i));
                }

                if (_source != null) {
                    return new DirectDataSetTableModel(_source.Table, columns);
                }

                if (_exactDictionaryRows != null || _dictionaryRows != null || _legacyDictionaryRows != null) {
                    // Resolve values through the original keys before changing their display names.
                    return new DirectDataSetTableModel(columns, GetBufferedRowsForReuse());
                }

                if (_hasCellValueRows) {
                    return new DirectDataSetTableModel(columns, _cellValueRows);
                }

                if (_cellValueBuffer != null) {
                    return new DirectDataSetTableModel(columns, _cellValueBuffer);
                }

                if (_typedCells != null) {
                    return new DirectDataSetTableModel(columns, _typedCells);
                }

                if (_objectRows != null) {
                    return new DirectDataSetTableModel(columns, _objectRows);
                }

                return new DirectDataSetTableModel(columns, GetBufferedRowsForReuse());
            }

            internal static DirectDataSetTableModel Snapshot(DataTable table, CancellationToken ct, bool eagerValueSnapshot = false) {
                var columns = CreateColumns(table);
                if (columns.Length == 8) {
                    return new DirectDataSetTableModel(columns, SnapshotEightColumnRows(table, columns, ct, eagerValueSnapshot));
                }

                if (eagerValueSnapshot && RequiresEagerValueSnapshot(columns)) {
                    return new DirectDataSetTableModel(columns, SnapshotRowsWithEagerValues(table, columns.Length, ct));
                }

                var rows = new object?[table.Rows.Count][];
                bool canCancel = ct.CanBeCanceled;
                for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++) {
                    if (canCancel) {
                        ct.ThrowIfCancellationRequested();
                    }

                    DataRow row = table.Rows[rowIndex];
                    var values = new object?[columns.Length];
                    for (int columnIndex = 0; columnIndex < columns.Length; columnIndex++) {
                        object? value = row[columnIndex];
                        values[columnIndex] = value == DBNull.Value ? null : value;
                    }

                    rows[rowIndex] = values;
                }

                return new DirectDataSetTableModel(columns, rows);
            }

            private static bool RequiresEagerValueSnapshot(DirectDataSetColumnModel[] columns) {
                for (int i = 0; i < columns.Length; i++) {
                    if (RequiresEagerValueSnapshot(columns[i].DataType)) {
                        return true;
                    }
                }

                return false;
            }

            private static bool RequiresEagerValueSnapshot(Type type)
                => type == typeof(string)
                    || (type != typeof(bool)
                        && type != typeof(DateTime)
                        && type != typeof(DateTimeOffset)
                        && type != typeof(TimeSpan)
                        && type != typeof(double)
                        && type != typeof(float)
                        && type != typeof(decimal)
                        && type != typeof(sbyte)
                        && type != typeof(byte)
                        && type != typeof(short)
                        && type != typeof(ushort)
                        && type != typeof(int)
                        && type != typeof(uint)
                        && type != typeof(long)
                        && type != typeof(ulong)
#if NET6_0_OR_GREATER
                        && type != typeof(DateOnly)
                        && type != typeof(TimeOnly)
#endif
                    );

            private static object?[][] SnapshotRowsWithEagerValues(DataTable table, int columnCount, CancellationToken ct) {
                var rows = new object?[table.Rows.Count][];
                bool canCancel = ct.CanBeCanceled;
                for (int rowIndex = 0; rowIndex < rows.Length; rowIndex++) {
                    if (canCancel) {
                        ct.ThrowIfCancellationRequested();
                    }

                    DataRow row = table.Rows[rowIndex];
                    var values = new object?[columnCount];
                    for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
                        if (canCancel) {
                            ct.ThrowIfCancellationRequested();
                        }

                        values[columnIndex] = SnapshotValueForEagerWrite(row[columnIndex]);
                    }

                    rows[rowIndex] = values;
                }

                return rows;
            }

            private static object? SnapshotValueForEagerWrite(object? value) {
                switch (value) {
                    case null:
                    case DBNull:
                        return null;
                    case DirectFormulaCellValue:
                    case DirectTypedCellValue:
                    case bool:
                    case DateTime:
                    case DateTimeOffset:
                    case TimeSpan:
                    case double:
                    case float:
                    case decimal:
                    case sbyte:
                    case byte:
                    case short:
                    case ushort:
                    case int:
                    case uint:
                    case long:
                    case ulong:
#if NET6_0_OR_GREATER
                    case DateOnly:
                    case TimeOnly:
#endif
                        return value;
                    case string text:
                        try {
                            CoerceValueHelper.ValidateSharedStringLength(text, nameof(value));
                            return text;
                        } catch (Exception exception) {
                            throw new DirectTabularValueSnapshotException(exception);
                        }
                    default:
                        try {
                            string text = value is byte[] bytes ? System.Convert.ToBase64String(bytes) : value.ToString() ?? string.Empty;
                            CoerceValueHelper.ValidateSharedStringLength(text, nameof(value));
                            return text;
                        } catch (Exception exception) {
                            throw new DirectTabularValueSnapshotException(exception);
                        }
                }
            }

            private static object?[][] SnapshotEightColumnRows(
                DataTable table,
                DirectDataSetColumnModel[] columns,
                CancellationToken ct,
                bool eagerValueSnapshot) {
                var rows = new object?[table.Rows.Count][];
                bool canCancel = ct.CanBeCanceled;
                bool eager0 = eagerValueSnapshot && RequiresEagerValueSnapshot(columns[0].DataType);
                bool eager1 = eagerValueSnapshot && RequiresEagerValueSnapshot(columns[1].DataType);
                bool eager2 = eagerValueSnapshot && RequiresEagerValueSnapshot(columns[2].DataType);
                bool eager3 = eagerValueSnapshot && RequiresEagerValueSnapshot(columns[3].DataType);
                bool eager4 = eagerValueSnapshot && RequiresEagerValueSnapshot(columns[4].DataType);
                bool eager5 = eagerValueSnapshot && RequiresEagerValueSnapshot(columns[5].DataType);
                bool eager6 = eagerValueSnapshot && RequiresEagerValueSnapshot(columns[6].DataType);
                bool eager7 = eagerValueSnapshot && RequiresEagerValueSnapshot(columns[7].DataType);
                for (int rowIndex = 0; rowIndex < rows.Length; rowIndex++) {
                    if (canCancel) {
                        ct.ThrowIfCancellationRequested();
                    }

                    DataRow row = table.Rows[rowIndex];
                    object? value0 = row[0];
                    object? value1 = row[1];
                    object? value2 = row[2];
                    object? value3 = row[3];
                    object? value4 = row[4];
                    object? value5 = row[5];
                    object? value6 = row[6];
                    object? value7 = row[7];
                    if (eager0) value0 = SnapshotValueForEagerWrite(value0);
                    if (eager1) value1 = SnapshotValueForEagerWrite(value1);
                    if (eager2) value2 = SnapshotValueForEagerWrite(value2);
                    if (eager3) value3 = SnapshotValueForEagerWrite(value3);
                    if (eager4) value4 = SnapshotValueForEagerWrite(value4);
                    if (eager5) value5 = SnapshotValueForEagerWrite(value5);
                    if (eager6) value6 = SnapshotValueForEagerWrite(value6);
                    if (eager7) value7 = SnapshotValueForEagerWrite(value7);
                    rows[rowIndex] = new object?[] {
                        value0 == DBNull.Value ? null : value0,
                        value1 == DBNull.Value ? null : value1,
                        value2 == DBNull.Value ? null : value2,
                        value3 == DBNull.Value ? null : value3,
                        value4 == DBNull.Value ? null : value4,
                        value5 == DBNull.Value ? null : value5,
                        value6 == DBNull.Value ? null : value6,
                        value7 == DBNull.Value ? null : value7
                    };
                }

                return rows;
            }

            private static DirectDataSetColumnModel[] CreateColumns(DataTable table) {
                var columns = new DirectDataSetColumnModel[table.Columns.Count];
                for (int i = 0; i < columns.Length; i++) {
                    columns[i] = new DirectDataSetColumnModel(table.Columns[i].ColumnName, table.Columns[i].DataType);
                }

                return columns;
            }

            internal int ColumnCount => _columns!.Length;

            internal int RowCount => _source != null ? _source.RowCount : _cellValueBuffer?.RowCount ?? _typedCells?.RowCount ?? _arrayRows?.Length ?? _listRows?.Count ?? _objectRows?.Count ?? (_hasCellValueRows ? _cellValueRows.Count : (int?)null) ?? _exactDictionaryRows?.Count ?? _dictionaryRows?.Count ?? _legacyDictionaryRows!.Count;

            internal string GetColumnName(int index) => _columns![index].Name;

            internal Type GetColumnType(int index) => _columns![index].DataType;

            internal bool AllowObjectColumnKindInference => _objectRows == null && _cellValueBuffer == null;

            int IExcelSheetTabularRowSource.ColumnCount => ColumnCount;

            int IExcelSheetTabularRowSource.RowCount => RowCount;

            string IExcelSheetTabularRowSource.GetColumnName(int index) => GetColumnName(index);

            Type IExcelSheetTabularRowSource.GetColumnType(int index) => GetColumnType(index);

            object? IExcelSheetTabularRowSource.GetValue(int rowIndex, int columnIndex) => GetValue(rowIndex, columnIndex);

            bool IExcelSheetTabularRowSource.TryGetBufferedRow(int rowIndex, out object?[]? values) {
                values = GetBufferedRow(rowIndex);
                return values != null;
            }

            bool IExcelSheetTabularRowSource.TryGetFlatValues(out object?[] values, out int columnCount) {
                if (_hasCellValueRows) {
                    values = _cellValueRows.Values;
                    columnCount = _cellValueRows.ColumnCount;
                    return true;
                }

                values = Array.Empty<object?>();
                columnCount = 0;
                return false;
            }

            internal string[] CreateColumnNameArray() {
                if (_columnNameArray != null) {
                    return _columnNameArray;
                }

                var columnNames = new string[_columns!.Length];
                for (int i = 0; i < columnNames.Length; i++) {
                    columnNames[i] = _columns[i].Name;
                }

                _columnNameArray = columnNames;
                return columnNames;
            }

            private static bool HasCaseInsensitiveDuplicateColumnNames(IReadOnlyList<string> columnNames) {
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < columnNames.Count; i++) {
                    if (!seen.Add(columnNames[i] ?? string.Empty)) {
                        return true;
                    }
                }

                return false;
            }

            internal int[]? GetStringCandidateColumnIndexes() => _stringCandidateColumnIndexes;

            private static int[]? CreateStringCandidateColumnIndexes(DirectDataSetColumnModel[] columns) {
                int[]? indexes = null;
                int count = 0;
                for (int i = 0; i < columns.Length; i++) {
                    Type dataType = columns[i].DataType;
                    if (dataType != typeof(string) && dataType != typeof(object)) {
                        continue;
                    }

                    indexes ??= new int[columns.Length];
                    indexes[count++] = i;
                }

                if (indexes == null) {
                    return null;
                }

                if (count == indexes.Length) {
                    return indexes;
                }

                Array.Resize(ref indexes, count);
                return indexes;
            }

            internal DataRow? GetSourceRow(int rowIndex) => _source?.Table.Rows[rowIndex];

            internal bool HasSourceRows => _source != null;

            internal bool TryGetExactDictionaryRows(out IReadOnlyList<Dictionary<string, object?>> rows) {
                if (_exactDictionaryRows != null) {
                    rows = _exactDictionaryRows;
                    return true;
                }

                rows = Array.Empty<Dictionary<string, object?>>();
                return false;
            }

            internal bool TryGetDictionaryRows(out IReadOnlyList<IReadOnlyDictionary<string, object?>> rows) {
                if (_dictionaryRows != null) {
                    rows = _dictionaryRows;
                    return true;
                }

                rows = Array.Empty<IReadOnlyDictionary<string, object?>>();
                return false;
            }

            internal bool TryGetLegacyDictionaryRows(out IReadOnlyList<System.Collections.IDictionary> rows) {
                if (_legacyDictionaryRows != null) {
                    rows = _legacyDictionaryRows;
                    return true;
                }

                rows = Array.Empty<System.Collections.IDictionary>();
                return false;
            }

            internal bool TryGetBufferedRows(out DirectBufferedRows rows) {
                if (_arrayRows != null) {
                    rows = new DirectBufferedRows(_arrayRows);
                    return true;
                }

                if (_listRows != null) {
                    rows = new DirectBufferedRows(_listRows);
                    return true;
                }

                rows = default;
                return false;
            }

            internal bool TryGetCellValueRows(out DirectCellValueRows rows) {
                if (_hasCellValueRows) {
                    rows = _cellValueRows;
                    return true;
                }

                rows = default;
                return false;
            }

            internal ExcelCellValueBuffer? CellValueBuffer => _cellValueBuffer;

            internal ExcelTabularCellValues? TypedCells => _typedCells;

            internal bool TryGetObjectRows(out IDirectObjectRows rows) {
                if (_objectRows != null) {
                    rows = _objectRows;
                    return true;
                }

                rows = null!;
                return false;
            }

            internal bool HasKnownRowCount => _objectRows?.HasKnownCount ?? true;

            internal object?[]? GetBufferedRow(int rowIndex) {
                if (_arrayRows != null) {
                    return _arrayRows[rowIndex];
                }

                return _listRows?[rowIndex];
            }

            internal object? GetValue(int rowIndex, int columnIndex) {
                object? value;
                if (_source != null) {
                    value = _source.Table.Rows[rowIndex][columnIndex];
                } else if (_exactDictionaryRows != null) {
                    value = _exactDictionaryRows[rowIndex].TryGetValue(GetColumnName(columnIndex), out object? dictionaryValue)
                        ? dictionaryValue
                        : null;
                } else if (_dictionaryRows != null) {
                    value = _dictionaryRows[rowIndex].TryGetValue(GetColumnName(columnIndex), out object? dictionaryValue)
                        ? dictionaryValue
                        : null;
                } else if (_legacyDictionaryRows != null) {
                    value = GetLegacyDictionaryValue(_legacyDictionaryRows[rowIndex], GetColumnName(columnIndex), _legacyDictionaryExactKeyLookup);
                } else if (_cellValueBuffer != null) {
                    value = _cellValueBuffer.GetValue(rowIndex, columnIndex);
                } else if (_typedCells != null) {
                    value = _typedCells.GetValue((rowIndex * _typedCells.ColumnCount) + columnIndex);
                } else if (_hasCellValueRows) {
                    value = _cellValueRows.GetValue(rowIndex, columnIndex);
                } else if (_objectRows != null) {
                    value = _objectRows.GetValue(rowIndex, columnIndex);
                } else {
                    value = GetBufferedRow(rowIndex)![columnIndex];
                }

                return value == DBNull.Value ? null : value;
            }

            internal static object? GetLegacyDictionaryValue(System.Collections.IDictionary dictionary, string column, bool exactKeyLookup = false) {
                if (dictionary.Contains(column)) {
                    return dictionary[column];
                }

                if (exactKeyLookup) {
                    return null;
                }

                foreach (System.Collections.DictionaryEntry entry in dictionary) {
                    string? key = entry.Key?.ToString();
                    if (string.Equals(key, column, StringComparison.OrdinalIgnoreCase)) {
                        return entry.Value;
                    }
                }

                return null;
            }
        }
    }
}
