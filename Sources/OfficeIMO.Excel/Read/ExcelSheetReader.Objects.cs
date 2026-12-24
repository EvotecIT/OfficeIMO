using System.Globalization;
using System.Diagnostics.CodeAnalysis;
using System.Reflection;
using System.Text;
using System.ComponentModel;
using System.Linq.Expressions;
using System.Runtime.Serialization;
using System.Collections.Concurrent;
using System.Xml;
using System.Data;
using System.Data.Common;
using OfficeIMO.Data;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Object-mapping readers for <see cref="ExcelSheetReader"/>.
    /// </summary>
    internal sealed partial class ExcelSheetReader {
        /// <summary>
        /// Reads a rectangular range and maps rows (excluding the header row) into instances of T.
        /// Header cells are matched to public writable properties on T by name (case-insensitive).
        /// </summary>
        public IEnumerable<T> ReadObjects<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string a1Range, OfficeIMO.Excel.ExcelExecutionMode? mode = null, CancellationToken ct = default) where T : new() =>
            ExcelReadCancellation.ObservePerItem(ReadObjectsCore<T>(a1Range, mode, ct), ct);

        private IEnumerable<T> ReadObjectsCore<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string a1Range, OfficeIMO.Excel.ExcelExecutionMode? mode, CancellationToken ct) where T : new() {
            var (r1, c1, r2, c2) = ExcelA1.ParseRange(a1Range);
            if (r1 > r2 || c1 > c2) throw new ArgumentException($"Invalid range '{a1Range}'.");

            int rows = r2 - r1 + 1;
            int cols = c2 - c1 + 1;
            long cellCount = (long)rows * cols;
            if (_opt.MaxRangeCells <= 0) {
                throw new ArgumentOutOfRangeException(nameof(_opt.MaxRangeCells), "Maximum dense range cell count must be positive.");
            }

            if (cellCount > _opt.MaxRangeCells) {
                throw ExcelReadLimitFailure.Create(nameof(ExcelReaderOptions.MaxRangeCells), _opt.MaxRangeCells,
                    $"Range '{a1Range}' contains {cellCount.ToString(CultureInfo.InvariantCulture)} cells, exceeding the configured limit of {_opt.MaxRangeCells.ToString(CultureInfo.InvariantCulture)}.");
            }

            if (rows <= 1 || cols == 0) return Array.Empty<T>();

            var policy = _opt.Execution;
            var requested = mode ?? policy.Mode;
            var decided = requested;
            int workload = rows * cols;
            bool decisionReported = false;
            void ReportActual(OfficeIMO.Excel.ExcelExecutionMode actual) {
                if (decisionReported) return;
                policy.ReportDecision("ReadObjectsAs", workload, actual);
                decisionReported = true;
            }
            if (decided != OfficeIMO.Excel.ExcelExecutionMode.Parallel
                && _opt.CellValueConverter == null
                && _opt.TypeConverter == null
                && RangeReachesDeclaredWorksheetEnd(r2)
                && TryReadObjectsFromUtf8Materialized<T>(a1Range, r1, c1, r2, c2, cols, ct, out var utf8Rows)) {
                ReportActual(OfficeIMO.Excel.ExcelExecutionMode.Sequential);
                return utf8Rows;
            }

            if (decided == OfficeIMO.Excel.ExcelExecutionMode.Parallel
                && TryReadObjectsParallelFast<T>(a1Range, ct, out var qualifiedParallelRows)) {
                ReportActual(OfficeIMO.Excel.ExcelExecutionMode.Parallel);
                return qualifiedParallelRows;
            }

            // Qualify row order before invoking converters or property setters.
            // A later row fragment can replace an earlier value completely.
            bool ordered = CanUseTypedObjectXmlReader()
                ? RowsAreSortedWithinRangeXmlFast(r1, r2, ct)
                : RowsAreSortedWithinRange(r1, r2, ct);
            if (!ordered) {
                ReportActual(OfficeIMO.Excel.ExcelExecutionMode.Sequential);
                return ReadObjectsStreamBufferedIterator<T>(a1Range, r1, c1, r2, c2, cols, ct, enforcePendingLimit: false).ToList();
            }

            if (decided == OfficeIMO.Excel.ExcelExecutionMode.Auto) {
                if (ShouldUseOrderedBufferedXmlStream(rows, c1, c2)
                    && TryReadObjectsStreamOrderedXmlFast<T>(a1Range, r1, c1, r2, c2, rows, cols, ct, out var orderedRows)) {
                    ReportActual(OfficeIMO.Excel.ExcelExecutionMode.Sequential);
                    return orderedRows;
                }

                if (TryReadObjectsFromXmlMaterialized<T>(a1Range, r1, c1, r2, c2, rows, cols, ct, out var automaticStreamResult)) {
                    ReportActual(OfficeIMO.Excel.ExcelExecutionMode.Sequential);
                    return automaticStreamResult;
                }

                if (TryReadObjectsSequentialSinglePass<T>(a1Range, r1, c1, r2, c2, rows, cols, ct, out var automaticSinglePassResult)) {
                    ReportActual(OfficeIMO.Excel.ExcelExecutionMode.Sequential);
                    return automaticSinglePassResult;
                }

                decided = policy.Decide("ReadObjectsAs", workload);
                decisionReported = true;
            }

            if (decided != OfficeIMO.Excel.ExcelExecutionMode.Parallel
                && TryReadObjectsFromXmlMaterialized<T>(a1Range, r1, c1, r2, c2, rows, cols, ct, out var streamResult)) {
                ReportActual(OfficeIMO.Excel.ExcelExecutionMode.Sequential);
                return streamResult;
            }

            if (decided != OfficeIMO.Excel.ExcelExecutionMode.Parallel
                && TryReadObjectsSequentialSinglePass<T>(a1Range, r1, c1, r2, c2, rows, cols, ct, out var singlePassResult)) {
                ReportActual(OfficeIMO.Excel.ExcelExecutionMode.Sequential);
                return singlePassResult;
            }

            if (decided != OfficeIMO.Excel.ExcelExecutionMode.Parallel) {
                if (TryReadObjectsFromFastRange<T>(a1Range, r1, c1, rows, cols, ct, out var rangeResult)) {
                    ReportActual(OfficeIMO.Excel.ExcelExecutionMode.Sequential);
                    return rangeResult;
                }

                if (TryReadObjectsSequentialSinglePass<T>(a1Range, r1, c1, r2, c2, rows, cols, ct, out var fastResult)) {
                    ReportActual(OfficeIMO.Excel.ExcelExecutionMode.Sequential);
                    return fastResult;
                }

                ReportActual(OfficeIMO.Excel.ExcelExecutionMode.Sequential);
                return ReadObjectsSequential<T>(a1Range, r1, c1, r2, c2, rows, cols, ct);
            }

            if (TryReadObjectsParallelFast<T>(a1Range, ct, out List<T> parallelFastResult)) {
                ReportActual(OfficeIMO.Excel.ExcelExecutionMode.Parallel);
                return parallelFastResult;
            }

            ReportActual(OfficeIMO.Excel.ExcelExecutionMode.Parallel);
            var rawCells = SnapshotAndConvertRangeCells(r1, c1, r2, c2, "ReadObjectsAs", decided, ct, workload);

            // Build property map from normalized, disambiguated headers so repeated
            // source headers remain addressable instead of colliding.
            var headerValues = new object?[cols];
            foreach (var cell in rawCells) {
                if (cell.Row != r1) {
                    continue;
                }

                int cc = cell.Col - c1;
                if ((uint)cc < (uint)cols) {
                    headerValues[cc] = cell.TypedValue;
                }
            }

            var headers = ExcelHeaderNameHelper.BuildUniqueHeaders(cols, c => ExcelCellValueText.FormatHeader(headerValues[c], _opt.Culture), _opt.NormalizeHeaders);

            var headerBindings = GetTypedHeaderBindings<T>(headers, a1Range);
            var map = headerBindings.Bindings;
            bool canCancel = ct.CanBeCanceled;

            if (canCancel) {
                ct.ThrowIfCancellationRequested();
            }

            int dataRowCount = rows - 1;
            var result = new List<T>(dataRowCount);
            bool[]? populatedRows = _opt.SkipEmptyMappedRows
                ? FindPopulatedTypedRows(rawCells, map, r1, c1, dataRowCount, ct)
                : null;
            for (int r = 0; r < dataRowCount; r++) {
                if (canCancel && (r & 1023) == 0) {
                    ct.ThrowIfCancellationRequested();
                }

                result.Add(populatedRows == null || populatedRows[r] ? new T() : default!);
            }

            for (int i = 0; i < rawCells.Count; i++) {
                if (canCancel && (i & 1023) == 0) {
                    ct.ThrowIfCancellationRequested();
                }

                var cell = rawCells[i];
                if (cell.Row <= r1) {
                    continue;
                }

                int rr = cell.Row - r1 - 1;
                int cc = cell.Col - c1;
                if ((uint)rr >= (uint)result.Count || (uint)cc >= (uint)cols
                    || (populatedRows != null && !populatedRows[rr])) {
                    continue;
                }

                var binding = map[cc];
                if (binding == null) {
                    continue;
                }

                if (ApplyRejectedDateCell(ClassifyDateCell(cell, binding), cell.RawText!, binding, result[rr])) {
                    continue;
                }

                object? converted = cell.TypedValue is null ? null : TryChangeType(cell.TypedValue, binding, _opt.Culture, cell);

                if (canCancel) {
                    ct.ThrowIfCancellationRequested();
                }

                if (converted is not null || binding.IsNullable) {
                    binding.SetValue(result[rr], converted);
                }
            }

            if (populatedRows != null) {
                int rowOffset = 0;
                result.RemoveAll(_ => !populatedRows[rowOffset++]);
            }
            return result;
        }

        private static bool[] FindPopulatedTypedRows<T>(
            List<CellRaw> cells, TypedPropertyBinding<T>?[] bindings, int firstRow, int firstColumn,
            int dataRowCount, CancellationToken ct) {
            var populatedRows = new bool[dataRowCount];
            for (int i = 0; i < cells.Count; i++) {
                if ((i & 1023) == 0) ct.ThrowIfCancellationRequested();

                CellRaw cell = cells[i];
                int row = cell.Row - firstRow - 1;
                int column = cell.Col - firstColumn;
                if ((uint)row < (uint)dataRowCount && (uint)column < (uint)bindings.Length
                    && bindings[column] != null && HasStoredTypedValue(cell)) {
                    populatedRows[row] = true;
                }
            }

            return populatedRows;
        }

        private static bool HasStoredTypedValue(CellRaw cell) =>
            cell.RawText != null || cell.InlineText != null || cell.FormulaText != null;

        private bool TryReadObjectsParallelFast<
            [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
            string a1Range,
            CancellationToken ct,
            out List<T> result) where T : new() {
            result = [];
            if (_opt.CellValueConverter != null || _opt.TypeConverter != null) return false;
            var (firstRow, _, lastRow, _) = ExcelA1.ParseRange(a1Range);
            if (lastRow - firstRow + 1 <= BufferedRangeStreamRowLimit) return false;
            int chunkRows = Math.Min(2048, _opt.MaxDataReaderChunkRows);
            if (chunkRows <= 0) return false;

            IDataReader? dataReader = null;
            try {
                dataReader = ReadRangeAsDataReaderCore(
                    a1Range,
                    headersInFirstRow: true,
                    chunkRows,
                    schemaSampleRows: 0,
                    OfficeIMO.Excel.ExcelExecutionMode.Sequential,
                    ct,
                    trackCellPresence: true);
                if (dataReader is not DbDataReader dbDataReader) return false;

                string[] headers = new string[dbDataReader.FieldCount];
                for (int ordinal = 0; ordinal < headers.Length; ordinal++) {
                    headers[ordinal] = dbDataReader.GetName(ordinal);
                }
                TypedPropertyBinding<T>?[] bindings = GetTypedHeaderBindings<T>(headers, a1Range).Bindings;
                CultureInfo culture = _opt.Culture;
                bool calendarLimitsCellDates = ExcelCellValueText.CalendarLimitsCellDates(culture);

                var mappingOptions = new ParallelRowMappingOptions {
                    MaxDegreeOfParallelism = _opt.Execution.MaxDegreeOfParallelism,
                    BatchSize = 2048
                };
                void Capture(DbDataReader source, object?[] values) =>
                    CaptureBufferedExcelValues(source, values, bindings, culture, calendarLimitsCellDates);

                result = dbDataReader.RowsAsParallelValues(values => MapBufferedExcelValues(values, bindings),
                    mappingOptions, ct, Capture,
                    _opt.SkipEmptyMappedRows ? source => HasBufferedMappedValue(source, bindings) : null).ToList();
                return true;
            } catch (NotSupportedException) {
                result = [];
                return false;
            } finally {
                dataReader?.Dispose();
            }
        }

        private static bool HasBufferedMappedValue<T>(DbDataReader reader, TypedPropertyBinding<T>?[] bindings) {
            for (int ordinal = 0; ordinal < bindings.Length; ordinal++) {
                if (bindings[ordinal] != null && !reader.IsDBNull(ordinal)) return true;
            }
            return false;
        }

        private T MapBufferedExcelValues<T>(
            object?[] values,
            TypedPropertyBinding<T>?[] bindings) where T : new() {
            var target = new T();
            int count = Math.Min(values.Length, bindings.Length);
            for (int ordinal = 0; ordinal < count; ordinal++) {
                TypedPropertyBinding<T>? binding = bindings[ordinal];
                if (binding == null) continue;

                object? value = values[ordinal];
                if (ReferenceEquals(value, MissingTypedCell)) continue;
                if (value == null || value == DBNull.Value) {
                    if (binding.IsNullable) binding.SetValue(target, null);
                    continue;
                }

                object? converted = TryChangeType(value, binding, _opt.Culture);
                if (converted is not null || binding.IsNullable) {
                    binding.SetValue(target, converted);
                }
            }

            return target;
        }

        private static void CaptureBufferedExcelValues<T>(
            DbDataReader reader, object?[] values, TypedPropertyBinding<T>?[] bindings,
            CultureInfo culture, bool calendarLimitsCellDates) where T : new() {
            for (int ordinal = 0; ordinal < bindings.Length; ordinal++) {
                TypedPropertyBinding<T>? binding = bindings[ordinal];
                if (binding != null) {
                    // Text bound to a date or time may be a rejected date cell; the cell-aware path decides.
                    if (IsDateOrTimeDestination(binding.DestinationType) && !reader.IsDBNull(ordinal) && reader.GetValue(ordinal) is string) {
                        throw new NotSupportedException("Text bound to a date or time is mapped by the cell-aware path.");
                    }
                    // A date the culture's calendar cannot show keeps its cell text, which only the cell-aware path has.
                    if (binding.DestinationType == typeof(string) && calendarLimitsCellDates && !reader.IsDBNull(ordinal)
                        && reader.GetValue(ordinal) is DateTime date && !ExcelCellValueText.FitsCalendar(date, culture)) {
                        throw new NotSupportedException("A date outside the culture's calendar is mapped by the cell-aware path.");
                    }
                    object? value = DataReaderMappingValue.Read(reader, ordinal, binding.DestinationType);
                    if ((value == null || value == DBNull.Value) && (reader is ExcelXmlRangeDataReader xml && !xml.IsCellPresent(ordinal)
                        || reader is ExcelRangeDataReader chunked && !chunked.IsCellPresent(ordinal))) {
                        values[ordinal] = MissingTypedCell;
                        continue;
                    }
                    values[ordinal] = value is DataReaderMappingValue numeric ? numeric.Numeric : value;
                }
            }
        }

        private static readonly object MissingTypedCell = new object();

        private static bool IsDateOrTimeDestination(Type destinationType) {
            Type type = Nullable.GetUnderlyingType(destinationType) ?? destinationType;
            return type == typeof(DateTime) || type == typeof(DateTimeOffset)
#if NET6_0_OR_GREATER
                || type == typeof(DateOnly) || type == typeof(TimeOnly)
#endif
                ;
        }

        private bool TryReadObjectsFromXmlMaterialized<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
            string a1Range,
            int r1,
            int c1,
            int r2,
            int c2,
            int rows,
            int cols,
            CancellationToken ct,
            out List<T> result) where T : new() {
            result = [];

            if (!CanStreamWorksheetPart()) {
                return false;
            }

            int dataRowCount = rows - 1;
            bool skipEmptyRows = _opt.SkipEmptyMappedRows;
            result = skipEmptyRows ? new List<T>() : new List<T>(dataRowCount);
            for (int i = 0; !skipEmptyRows && i < dataRowCount; i++) {
                result.Add(new T());
            }

            using var stream = OpenReaderWorksheetStream(default);
            RewindWorksheetStream(stream);
            using var reader = OpenWorksheetXmlReader(stream);
            var worksheetRows = new WorksheetXmlRowSelector();
            bool canCancel = ct.CanBeCanceled;
            TypedPropertyBinding<T>?[]? bindings = null;
            bool canTrackMappedColumns = false;
            ulong mappedColumns = 0;
            int nextRowIndex = 1;
            bool sawRow = false;

            while (reader.Read()) {
                if (canCancel) {
                    ct.ThrowIfCancellationRequested();
                }

                if (!worksheetRows.IsRowElement(reader)) {
                    continue;
                }

                sawRow = true;
                int rowIndex = ParsePositiveIntAttribute(ReadXmlReferenceAttribute(reader).Text);
                if (rowIndex <= 0) {
                    rowIndex = ResolveImplicitXmlRowIndex(reader, nextRowIndex, ct);
                }

                nextRowIndex = rowIndex + 1;
                if (rowIndex < r1 || rowIndex > r2) {
                    SkipXmlElement(reader, "row");
                    continue;
                }

                if (rowIndex == r1) {
                    object?[] headerValues = ReadXmlRowValues(reader, rowIndex, c1, c2, cols, ct);
                    var headers = ExcelHeaderNameHelper.BuildUniqueHeaders(cols, c => ExcelCellValueText.FormatHeader(headerValues[c], _opt.Culture), _opt.NormalizeHeaders);
                    bindings = GetTypedHeaderBindings<T>(headers, a1Range).Bindings;
                    canTrackMappedColumns = TryGetMappedColumnMask(bindings, out mappedColumns);
                    continue;
                }

                if (bindings == null) {
                    result = [];
                    return false;
                }

                int resultIndex = rowIndex - r1 - 1;
                if ((uint)resultIndex >= (uint)dataRowCount) {
                    SkipXmlElement(reader, "row");
                    continue;
                }

                T target = skipEmptyRows ? default! : result[resultIndex];
                if (TryReadXmlTypedRow(reader, rowIndex, c1, c2, bindings,
                    canTrackMappedColumns, mappedColumns, skipEmptyRows, ref target, ct) && skipEmptyRows) {
                    result.Add(target);
                }
            }

            if (!sawRow) {
                result = [];
                return false;
            }

            if (bindings == null) {
                bindings = CreateTypedHeaderBindingsFromMissingRow<T>(a1Range, cols);
            }

            return bindings != null;
        }

        private bool TryReadObjectsFromFastRange<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
            string a1Range,
            int r1,
            int c1,
            int rows,
            int cols,
            CancellationToken ct,
            out List<T> result) where T : new() {
            result = [];

            if (_opt.CellValueConverter != null
                || _opt.TypeConverter != null
                || !CanUseXmlFastReader()) {
                return false;
            }

            object?[,] values = ReadRange(a1Range, OfficeIMO.Excel.ExcelExecutionMode.Sequential, ct);
            var headers = ExcelHeaderNameHelper.BuildUniqueHeaders(cols, c => ExcelCellValueText.FormatHeader(values[0, c], _opt.Culture), _opt.NormalizeHeaders);
            var headerBindings = GetTypedHeaderBindings<T>(headers, a1Range);
            var bindings = headerBindings.Bindings;

            int dataRowCount = rows - 1;
            result = new List<T>(dataRowCount);
            bool canCancel = ct.CanBeCanceled;
            for (int r = 1; r < rows; r++) {
                if (canCancel && (r & 1023) == 0) {
                    ct.ThrowIfCancellationRequested();
                }

                if (_opt.SkipEmptyMappedRows && !HasStoredMappedValue(values, r, bindings)) continue;

                var target = new T();
                for (int c = 0; c < cols; c++) {
                    var binding = bindings[c];
                    if (binding == null) {
                        continue;
                    }

                    object? value = values[r, c];
                    if (value == null) {
                        if (binding.IsNullable) {
                            binding.SetValue(target, null);
                        }

                        continue;
                    }

                    if (_opt.TreatDatesUsingNumberFormat
                        && value is DateTime
                        && IsNumericBindingDestination(binding.BindingKind)) {
                        result = [];
                        return false;
                    }

                    // Text bound to a date or time may be a rejected date cell, and a date the culture's calendar cannot
                    // show should keep its cell text; the cell-aware path decides both.
                    if (value is string && IsDateOrTimeDestination(binding.DestinationType)
                        || value is DateTime date && binding.DestinationType == typeof(string) && !ExcelCellValueText.FitsCalendar(date, _opt.Culture)) {
                        result = [];
                        return false;
                    }

                    object? converted = TryChangeType(value, binding, _opt.Culture);
                    if (converted is not null || binding.IsNullable) {
                        binding.SetValue(target, converted);
                    }
                }

                result.Add(target);
            }

            return true;
        }

        private static bool HasStoredMappedValue<T>(object?[,] values, int row, TypedPropertyBinding<T>?[] bindings) {
            for (int column = 0; column < bindings.Length; column++) {
                if (bindings[column] != null && values[row, column] != null) return true;
            }

            return false;
        }
    }
}
