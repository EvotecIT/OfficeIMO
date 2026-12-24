using System.Data;
using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>The number formats an appended table gives its cells: one per column, and those of dates and times in object columns.</summary>
        private readonly struct TabularAppendStyles {
            internal TabularAppendStyles(uint?[] columns, uint? objectDateTime, uint? objectTimeSpan) {
                Columns = columns;
                ObjectDateTime = objectDateTime;
                ObjectTimeSpan = objectTimeSpan;
            }

            internal uint?[] Columns { get; }

            internal uint? ObjectDateTime { get; }

            internal uint? ObjectTimeSpan { get; }

            internal uint? For(int offset, object? value) =>
                offset < Columns.Length && Columns[offset] is uint column ? column
                : TryGetObjectDataTableValueStyleIndex(value, ObjectDateTime, ObjectTimeSpan, out uint styleIndex) ? styleIndex
                : null;
        }

        private ExcelGridRow CreateTabularHeaderRow(
            int rowIndex,
            int startColumn,
            int columnCount,
            Func<int, string> getName,
            bool useDirectStringCells,
            ref Dictionary<string, int>? sharedStringIndexes,
            CancellationToken ct) {
            var row = new ExcelGridRow(rowIndex);
            for (int offset = 0; offset < columnCount; offset++) {
                ct.ThrowIfCancellationRequested();
                var (cellValue, cellType) = CoerceDataTableAppendValue(getName(offset), useDirectStringCells, ref sharedStringIndexes);
                AppendTabularCell(row, startColumn + offset, cellValue, cellType, style: null, columnCount);
            }

            return row;
        }

        private ExcelGridRow CreateDataTableValueRow(
            int rowIndex,
            int startColumn,
            DataRow dataRow,
            TabularAppendColumnKind[] columnKinds,
            in TabularAppendStyles styles,
            bool useDirectStringCells,
            ref Dictionary<string, int>? sharedStringIndexes,
            CancellationToken ct) {
            int columnCount = columnKinds.Length;
            var row = new ExcelGridRow(rowIndex);
            for (int offset = 0; offset < columnCount; offset++) {
                ct.ThrowIfCancellationRequested();
                object? value = dataRow[offset];
                AppendTabularValueCell(row, startColumn, offset, value == DBNull.Value ? null : value, columnCount, columnKinds[offset],
                    styles, useDirectStringCells, ref sharedStringIndexes);
            }

            return row;
        }

        private ExcelGridRow CreateTabularRowSourceValueRow(
            int rowIndex,
            int startColumn,
            object?[] values,
            int valueOffset,
            TabularAppendColumnKind[] columnKinds,
            in TabularAppendStyles styles,
            bool useDirectStringCells,
            ref Dictionary<string, int>? sharedStringIndexes,
            CancellationToken ct,
            bool preserveMissingValues) {
            int columnCount = columnKinds.Length;
            var row = new ExcelGridRow(rowIndex);
            for (int offset = 0; offset < columnCount; offset++) {
                ct.ThrowIfCancellationRequested();
                object? value = values[valueOffset + offset];
                AppendTabularValueCell(row, startColumn, offset, value == DBNull.Value ? null : value, columnCount, columnKinds[offset],
                    styles, useDirectStringCells, ref sharedStringIndexes, preserveMissingValues);
            }

            return row;
        }

        private ExcelGridRow CreateTabularRowSourceValueRow(
            int rowIndex,
            int startColumn,
            IExcelSheetTabularRowSource source,
            int sourceRowIndex,
            TabularAppendColumnKind[] columnKinds,
            in TabularAppendStyles styles,
            bool useDirectStringCells,
            ref Dictionary<string, int>? sharedStringIndexes,
            CancellationToken ct,
            bool preserveMissingValues) {
            int columnCount = columnKinds.Length;
            var row = new ExcelGridRow(rowIndex);
            for (int offset = 0; offset < columnCount; offset++) {
                ct.ThrowIfCancellationRequested();
                object? value = source.GetValue(sourceRowIndex, offset);
                AppendTabularValueCell(row, startColumn, offset, value == DBNull.Value ? null : value, columnCount, columnKinds[offset],
                    styles, useDirectStringCells, ref sharedStringIndexes, preserveMissingValues);
            }

            return row;
        }

        /// <summary>Appends a value cell; a number carries no type attribute.</summary>
        private static void AppendTabularCell(
            ExcelGridRow row,
            int column,
            string cellValue,
            ExcelCellValueType cellType,
            uint? style,
            int rowCapacity) =>
            row.AppendCompactCell(cellType == ExcelCellValueType.Number
                ? new ExcelStoredCell(column, style ?? 0U, style.HasValue, ExcelStoredCellType.Absent, cellValue)
                : ExcelStoredCell.Create(column, style, cellType, cellValue), rowCapacity);

        private void AppendTabularValueCell(
            ExcelGridRow row,
            int startColumn,
            int offset,
            object? value,
            int columnCount,
            TabularAppendColumnKind columnKind,
            in TabularAppendStyles styles,
            bool useDirectStringCells,
            ref Dictionary<string, int>? sharedStringIndexes,
            bool preserveMissingValues = true) {
            int column = startColumn + offset;
            uint? style = styles.For(offset, value);
            if (preserveMissingValues && (value == null || value == DBNull.Value)) {
                // Retain intentional missing coordinates without adding a custom style.
                uint missingStyle = GetMissingTabularCellStyleIndex();
                row.AppendCompactCell(new ExcelStoredCell(column, style ?? missingStyle, true, ExcelStoredCellType.Absent, null), columnCount);
                return;
            }

            var (cellValue, cellType) = CoerceTabularAppendValue(value, columnKind, useDirectStringCells, ref sharedStringIndexes);
            AppendTabularCell(row, column, cellValue, cellType, style, columnCount);
        }

        private (string cellValue, ExcelCellValueType cellType) CoerceTabularAppendValue(
            object? value,
            TabularAppendColumnKind columnKind,
            bool useDirectStringCells,
            ref Dictionary<string, int>? sharedStringIndexes) {
            switch (columnKind) {
                case TabularAppendColumnKind.String:
                    if (value is string text) {
                        return CoerceTabularAppendStringValue(text, useDirectStringCells, ref sharedStringIndexes);
                    }
                    break;
                case TabularAppendColumnKind.Double:
                    if (value is double doubleValue) return CoerceValueHelper.HandleNumber(doubleValue);
                    break;
                case TabularAppendColumnKind.Float:
                    if (value is float floatValue) return CoerceValueHelper.HandleNumber(floatValue);
                    break;
                case TabularAppendColumnKind.Decimal:
                    if (value is decimal decimalValue && ExcelExactNumber.FitsNumberCell(decimalValue)) return CoerceValueHelper.HandleDecimal(decimalValue);
                    break;
                case TabularAppendColumnKind.SignedInteger:
                    if (value is int intValue) return CoerceValueHelper.HandleSignedInteger(intValue);
                    if (value is long longValue && ExcelExactNumber.FitsNumberCell(longValue)) return CoerceValueHelper.HandleSignedInteger(longValue);
                    if (value is short shortValue) return CoerceValueHelper.HandleSignedInteger(shortValue);
                    if (value is sbyte sbyteValue) return CoerceValueHelper.HandleSignedInteger(sbyteValue);
                    break;
                case TabularAppendColumnKind.UnsignedInteger:
                    if (value is uint uintValue) return CoerceValueHelper.HandleUnsignedInteger(uintValue);
                    if (value is ulong ulongValue && ExcelExactNumber.FitsNumberCell(ulongValue)) return CoerceValueHelper.HandleUnsignedInteger(ulongValue);
                    if (value is ushort ushortValue) return CoerceValueHelper.HandleUnsignedInteger(ushortValue);
                    if (value is byte byteValue) return CoerceValueHelper.HandleUnsignedInteger(byteValue);
                    break;
                case TabularAppendColumnKind.Boolean:
                    if (value is bool boolValue) return CoerceValueHelper.HandleBoolean(boolValue);
                    break;
                case TabularAppendColumnKind.DateTime:
                    if (value is DateTime dateTimeValue) return CoerceValueHelper.HandleNumber(ExcelDateSystemConverter.ToSerial(dateTimeValue, _excelDocument.DateSystem));
                    break;
                case TabularAppendColumnKind.DateTimeOffset:
                    break;
#if NET6_0_OR_GREATER
                case TabularAppendColumnKind.DateOnly:
                    if (value is DateOnly dateOnlyValue) return CoerceValueHelper.HandleNumber(ExcelDateSystemConverter.ToSerial(dateOnlyValue.ToDateTime(TimeOnly.MinValue), _excelDocument.DateSystem));
                    break;
                case TabularAppendColumnKind.TimeOnly:
                    if (value is TimeOnly timeOnlyValue) return CoerceValueHelper.HandleNumber(ExcelDateSystemConverter.ToSerial(timeOnlyValue.ToTimeSpan()));
                    break;
#endif
                case TabularAppendColumnKind.TimeSpan:
                    if (value is TimeSpan timeSpanValue) return CoerceValueHelper.HandleNumber(ExcelDateSystemConverter.ToSerial(timeSpanValue));
                    break;
            }

            return CoerceDataTableAppendValue(value, useDirectStringCells, ref sharedStringIndexes);
        }

        private (string cellValue, ExcelCellValueType cellType) CoerceTabularAppendStringValue(
            string text,
            bool useDirectStringCells,
            ref Dictionary<string, int>? sharedStringIndexes) {
            return useDirectStringCells
                ? (CreatePlainAppendStringValue(text), ExcelCellValueType.String)
                : (CreatePlainAppendSharedStringValue(text, ref sharedStringIndexes), ExcelCellValueType.SharedString);
        }

        private (string cellValue, ExcelCellValueType cellType) CoerceDataTableAppendValue(
            object? value,
            bool useDirectStringCells,
            ref Dictionary<string, int>? sharedStringIndexes) {
            var indexes = sharedStringIndexes;
            string HandleString(string text) {
                return useDirectStringCells
                    ? CreatePlainAppendStringValue(text)
                    : CreatePlainAppendSharedStringValue(text, ref indexes);
            }

            var (cellValue, cellType) = CoerceValueHelper.Coerce(
                value,
                HandleString,
                _excelDocument.EffectiveDateTimeOffsetWriteStrategy,
                _excelDocument.DateSystem);
            sharedStringIndexes = indexes;

            if (useDirectStringCells && cellType == ExcelCellValueType.SharedString) {
                cellType = ExcelCellValueType.String;
            }

            return (cellValue, cellType);
        }

        private static string?[] BuildDataTableNumberFormats(DataTable table) {
            var formats = new string?[table.Columns.Count];
            for (int i = 0; i < table.Columns.Count; i++) {
                formats[i] = GetDataTableNumberFormat(table.Columns[i].DataType, value: null);
            }

            return formats;
        }

        private static string?[] BuildTabularRowSourceNumberFormats(IExcelSheetTabularRowSource source) {
            var formats = new string?[source.ColumnCount];
            for (int i = 0; i < source.ColumnCount; i++) {
                formats[i] = GetDataTableNumberFormat(source.GetColumnType(i), value: null);
            }

            return formats;
        }

        private static TabularAppendColumnKind[] BuildDataTableAppendColumnKinds(DataTable table) {
            var kinds = new TabularAppendColumnKind[table.Columns.Count];
            for (int i = 0; i < kinds.Length; i++) {
                kinds[i] = GetTabularAppendColumnKind(table.Columns[i].DataType);
            }

            return kinds;
        }

        private static TabularAppendColumnKind[] BuildTabularAppendColumnKinds(IExcelSheetTabularRowSource source) {
            var kinds = new TabularAppendColumnKind[source.ColumnCount];
            for (int i = 0; i < kinds.Length; i++) {
                kinds[i] = GetTabularAppendColumnKind(source.GetColumnType(i));
            }

            return kinds;
        }

        private static TabularAppendColumnKind GetTabularAppendColumnKind(Type type) {
            if (type == typeof(string)) return TabularAppendColumnKind.String;
            if (type == typeof(double)) return TabularAppendColumnKind.Double;
            if (type == typeof(float)) return TabularAppendColumnKind.Float;
            if (type == typeof(decimal)) return TabularAppendColumnKind.Decimal;
            if (type == typeof(int) || type == typeof(long) || type == typeof(short) || type == typeof(sbyte)) return TabularAppendColumnKind.SignedInteger;
            if (type == typeof(uint) || type == typeof(ulong) || type == typeof(ushort) || type == typeof(byte)) return TabularAppendColumnKind.UnsignedInteger;
            if (type == typeof(bool)) return TabularAppendColumnKind.Boolean;
            if (type == typeof(DateTime)) return TabularAppendColumnKind.DateTime;
            if (type == typeof(DateTimeOffset)) return TabularAppendColumnKind.DateTimeOffset;
#if NET6_0_OR_GREATER
            if (type == typeof(DateOnly)) return TabularAppendColumnKind.DateOnly;
            if (type == typeof(TimeOnly)) return TabularAppendColumnKind.TimeOnly;
#endif
            if (type == typeof(TimeSpan)) return TabularAppendColumnKind.TimeSpan;
            return TabularAppendColumnKind.General;
        }

        private static string? GetDataTableNumberFormat(Type type, object? value) {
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

        private static bool TryGetObjectDataTableValueStyleIndex(object? value, uint? dateTimeStyleIndex, uint? timeSpanStyleIndex, out uint styleIndex) {
            styleIndex = 0U;
            if (value is DateTime || value is DateTimeOffset
#if NET6_0_OR_GREATER
                || value is DateOnly
#endif
                ) {
                if (dateTimeStyleIndex.HasValue) {
                    styleIndex = dateTimeStyleIndex.Value;
                    return true;
                }

                return false;
            }

            if (value is TimeSpan
#if NET6_0_OR_GREATER
                || value is TimeOnly
#endif
                ) {
                if (timeSpanStyleIndex.HasValue) {
                    styleIndex = timeSpanStyleIndex.Value;
                    return true;
                }
            }

            return false;
        }
    }
}
