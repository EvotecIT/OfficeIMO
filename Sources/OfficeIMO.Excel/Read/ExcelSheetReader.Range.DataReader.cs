using OfficeIMO.OpenXml.Internal;
using System.Collections;
using System.Data;
using System.Data.Common;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Data-reader projections for <see cref="ExcelSheetReader"/> ranges.
    /// </summary>
    internal sealed partial class ExcelSheetReader {
        internal const int DataReaderChunkRows = 1024;

        private static bool NeedsStoredValuePresence(ExcelReaderOptions options) =>
            options.SkipEmptyMappedRows && options.CellValueConverter != null;

        internal IDataReader ReadUsedRangeAsDataReader(
            bool headersInFirstRow = true,
            int schemaSampleRows = 0,
            CancellationToken ct = default) {
            if (schemaSampleRows == 0
                && TryCreateIndexedUsedRangeDataReader(headersInFirstRow, ct, out IDataReader? indexedReader)) {
                return indexedReader!;
            }

            if (!_allowGeneralProjection && !CanUseRangeStreamXmlReader()) {
                RequireGeneralProjection();
            }

            if (_allowGeneralProjection && TryGetWorksheetCellPresence(out bool hasCells, ct) && !hasCells) {
                return new ExcelRangeDataReader(
                    Array.Empty<RangeChunk>(),
                    firstRow: 1,
                    lastRow: 0,
                    fieldCount: 0,
                    headersInFirstRow,
                    schemaSampleRows,
                    _opt,
                    _dateSystem,
                    ct);
            }

            bool rowsStrictlyIncreasing = ValidateDataReaderProjection(ct);
            if (!_allowGeneralProjection && (!rowsStrictlyIncreasing || _usedRangeA1 == null)) {
                RequireGeneralProjection();
            }
            string usedRange = GetUsedRangeA1(ct);
            return ReadRangeAsDataReaderCore(
                usedRange,
                headersInFirstRow: headersInFirstRow,
                chunkRows: Math.Min(DataReaderChunkRows, _opt.MaxDataReaderChunkRows),
                schemaSampleRows: schemaSampleRows,
                mode: null,
                ct: ct,
                trackCellPresence: false,
                rowsAlreadyQualified: rowsStrictlyIncreasing);
        }

        private bool TryCreateIndexedUsedRangeDataReader(
            bool headersInFirstRow,
            CancellationToken ct,
            out IDataReader? dataReader) {
            dataReader = null;
            if (!CanUseRangeStreamXmlReader()
                || !ExcelUtf8RangeRowSource.TryCreateForUsedRange(
                    this,
                    ct,
                    out ExcelUtf8RangeRowSource? source,
                    out int declaredFirstColumn)) {
                return false;
            }

            try {
                if (!source!.CellsFitWithinRange
                    || !source.TryGetUsedBounds(
                        out int firstRow,
                        out int firstColumn,
                        out int lastRow,
                        out int lastColumn)) {
                    source.Dispose();
                    return false;
                }

                int fieldCount = lastColumn - firstColumn + 1;
                if (fieldCount <= 0 || fieldCount > _opt.MaxDataReaderColumns) {
                    source.Dispose();
                    return false;
                }

                dataReader = new ExcelXmlRangeDataReader(
                    this,
                    firstRow,
                    firstColumn,
                    lastRow,
                    lastColumn,
                    fieldCount,
                    headersInFirstRow,
                    _opt,
                    ct,
                    source,
                    declaredFirstColumn);
                return true;
            } catch {
                source!.Dispose();
                throw;
            }
        }

        /// <summary>
        /// Creates a forward-only <see cref="IDataReader"/> over a rectangular range without
        /// materializing the full range. The reader buffers at most <paramref name="schemaSampleRows"/>
        /// data rows to infer column types, then continues from the worksheet stream.
        /// </summary>
        /// <param name="a1Range">A rectangular A1 range to read.</param>
        /// <param name="headersInFirstRow">When true, the first row supplies column names.</param>
        /// <param name="chunkRows">Number of worksheet rows requested from each streaming chunk.</param>
        /// <param name="schemaSampleRows">Maximum number of data rows buffered for schema inference.</param>
        /// <param name="mode">Optional execution mode used by the range stream.</param>
        /// <param name="ct">Cancellation token observed while streaming.</param>
        /// <returns>A forward-only reader that must be disposed after use.</returns>
        public IDataReader ReadRangeAsDataReader(
            string a1Range,
            bool headersInFirstRow = true,
            int chunkRows = 1024,
            int schemaSampleRows = 1024,
            OfficeIMO.Excel.ExcelExecutionMode? mode = null,
            CancellationToken ct = default) {
            return ReadRangeAsDataReaderCore(a1Range, headersInFirstRow, chunkRows, schemaSampleRows, mode, ct, trackCellPresence: false);
        }

        // Only the typed mapper distinguishes omitted cells from present nulls.
        // Ordinary data readers expose DBNull for both without retaining this metadata.
        private IDataReader ReadRangeAsDataReaderCore(
            string a1Range,
            bool headersInFirstRow,
            int chunkRows,
            int schemaSampleRows,
            OfficeIMO.Excel.ExcelExecutionMode? mode,
            CancellationToken ct,
            bool trackCellPresence,
            bool rowsAlreadyQualified = false) {
            ValidateDataReaderRangeOptions(_opt, chunkRows, schemaSampleRows);

            var (r1, c1, r2, c2) = ExcelA1.ParseRange(a1Range);
            if (r1 > r2 || c1 > c2) {
                throw new ArgumentException($"Invalid range '{a1Range}'.", nameof(a1Range));
            }

            int cols = c2 - c1 + 1;
            int rows = r2 - r1 + 1;
            // Rows of a wide sheet are read one at a time and sampled by what they hold, not buffered as whole rows.
            bool readsWideRows = cols >= ExcelSparseRowSlots.MinimumFields && CanUseRangeStreamXmlReader();
            if (readsWideRows && schemaSampleRows > 0 && !trackCellPresence) {
                var rowReader = (DbDataReader)ReadRangeAsDataReaderCore(a1Range, headersInFirstRow, chunkRows, schemaSampleRows: 0,
                    mode, ct, trackCellPresence, rowsAlreadyQualified);
                return ExcelSchemaInferenceDataReader.Create(rowReader, schemaSampleRows, _opt.MaxDataReaderSchemaSampleRows,
                    _opt.MaxDataReaderBufferedCells, _opt.Culture, _dateSystem, ct, NeedsStoredValuePresence(_opt));
            }
            ValidateDataReaderRangeShape(_opt, rows, cols, headersInFirstRow, schemaSampleRows);
            if (schemaSampleRows == 0
                && (!_allowGeneralProjection || readsWideRows || rows > BufferedRangeStreamRowLimit)
                && CanUseRangeStreamXmlReader()) {
                ValidateDataReaderBufferedRows(_opt, 1, cols);

                return new ExcelXmlRangeDataReader(this, r1, c1, r2, c2, cols, headersInFirstRow, _opt, ct,
                    trackCellPresence: trackCellPresence, rowsAlreadyQualified: rowsAlreadyQualified);
            }

            ValidateDataReaderBufferedRows(_opt, Math.Min(rows, chunkRows), cols);
            if (schemaSampleRows == 0
                && CanUseRangeStreamXmlReader()
                && TryCreateUtf8SourceToWorksheetEnd(r1, c1, r2, cols, ct, out ExcelUtf8RangeRowSource? source)) {
                return new ExcelXmlRangeDataReader(this, r1, c1, r2, c2, cols, headersInFirstRow, _opt, ct,
                    source, utf8SourceFirstColumn: c1, trackCellPresence: trackCellPresence);
            }

            IEnumerable<RangeChunk> chunks = ReadRangeStreamForDataReader(a1Range, chunkRows, mode, ct, trackCellPresence);
            return new ExcelRangeDataReader(chunks, r1, r2, cols, headersInFirstRow, schemaSampleRows, _opt, _dateSystem, ct);
        }

        private IEnumerable<RangeChunk> ReadRangeStreamForDataReader(
            string a1Range,
            int chunkRows,
            OfficeIMO.Excel.ExcelExecutionMode? mode,
            CancellationToken ct,
            bool trackCellPresence) {
            if (chunkRows <= 0) {
                throw new ArgumentOutOfRangeException(nameof(chunkRows), "Chunk row count must be greater than zero.");
            }

            var (r1, c1, r2, c2) = ExcelA1.ParseRange(a1Range);
            if (r1 > r2 || c1 > c2) {
                yield break;
            }

            if (ct.CanBeCanceled) {
                ct.ThrowIfCancellationRequested();
            }

            bool trackStoredValues = NeedsStoredValuePresence(_opt);
            if (CanUseRangeStreamXmlReader()
                && RowsAreSortedWithinRangeXmlFast(r1, r2, ct)) {
                foreach (var chunk in ReadRangeStreamXmlFast(r1, c1, r2, c2, chunkRows, ct, preserveDateSerial: true,
                             trackStoredValues: trackStoredValues)) {
                    yield return chunk;
                }

                yield break;
            }

            var sheetData = WorksheetRoot.Child(SpreadsheetXml, "sheetData");
            if (sheetData.IsNone) {
                yield break;
            }

            if (RowsAreSortedWithinRange(sheetData, r1, r2, ct)) {
                foreach (var chunk in ReadSortedDomRangeStream(sheetData, r1, c1, r2, c2, chunkRows, ct, trackCellPresence)) {
                    yield return chunk;
                }

                yield break;
            }

            foreach (var chunk in ReadUnsortedDomRangeStreamForDataReader(
                         sheetData,
                         r1,
                         c1,
                         r2,
                         c2,
                         chunkRows,
                         ct,
                         trackCellPresence)) {
                yield return chunk;
            }
        }

        private static int ConvertDataReaderInt32(object value, CultureInfo culture) {
            if (value is int intValue) return intValue;
            if (value is double doubleValue) return OfficeDecimalConversion.ToInt32(doubleValue);
            return (int)OfficeDecimalConversion.ChangeType(value, typeof(int), culture)!;
        }

        private static long ConvertDataReaderInt64(object value, CultureInfo culture) {
            if (value is double doubleValue) return OfficeDecimalConversion.ToInt64(doubleValue);
            return (long)OfficeDecimalConversion.ChangeType(value, typeof(long), culture)!;
        }

        private static short ConvertDataReaderInt16(double value, CultureInfo culture) {
            if (value >= short.MinValue && value <= short.MaxValue) {
                short whole = (short)value;
                if (whole == value) return whole;
            }
            return ConvertDataReaderInt16((object)value, culture);
        }

        private static short ConvertDataReaderInt16(object value, CultureInfo culture) =>
            (short)OfficeDecimalConversion.ChangeType(value, typeof(short), culture)!;

        private static Dictionary<string, int> CreateOrdinalMap(string[] columnNames) {
            var ordinals = new Dictionary<string, int>(columnNames.Length, StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < columnNames.Length; i++) {
                ordinals[columnNames[i]] = i;
            }

            return ordinals;
        }

        private IEnumerable<RangeChunk> ReadSortedDomRangeStream(
            OfficeXmlNode sheetData,
            int r1,
            int c1,
            int r2,
            int c2,
            int chunkRows,
            CancellationToken ct,
            bool trackCellPresence) {
            int currentWindow = -1;
            var rows = new List<ReaderRow>();

            foreach (var row in EnumerateRowsWithCoordinates(sheetData, ct)) {
                if (ct.CanBeCanceled) {
                    ct.ThrowIfCancellationRequested();
                }

                int rowIndex = row.Index;
                if (rowIndex < r1) {
                    continue;
                }

                if (rowIndex > r2) {
                    break;
                }

                int window = (rowIndex - r1) / chunkRows;
                if (currentWindow >= 0 && window != currentWindow) {
                    yield return ConvertSortedDomChunk(rows, currentWindow, r1, c1, r2, c2, chunkRows, ct, trackCellPresence);
                    rows.Clear();
                }

                currentWindow = window;
                rows.Add(row);
            }

            if (rows.Count > 0) {
                yield return ConvertSortedDomChunk(rows, currentWindow, r1, c1, r2, c2, chunkRows, ct, trackCellPresence);
            }
        }

        private IEnumerable<RangeChunk> ReadUnsortedDomRangeStreamForDataReader(
            OfficeXmlNode sheetData,
            int r1,
            int c1,
            int r2,
            int c2,
            int chunkRows,
            CancellationToken ct,
            bool trackCellPresence) {
            var windows = new SortedDictionary<int, List<ReaderRow>>();
            foreach (ReaderRow row in EnumerateRowsWithCoordinates(sheetData, ct)) {
                ct.ThrowIfCancellationRequested();
                int rowIndex = row.Index;
                if (rowIndex < r1 || rowIndex > r2) {
                    continue;
                }

                int windowIndex = (rowIndex - r1) / chunkRows;
                if (!windows.TryGetValue(windowIndex, out List<ReaderRow>? rows)) {
                    rows = new List<ReaderRow>();
                    windows.Add(windowIndex, rows);
                }

                rows.Add(row);
            }

            foreach (KeyValuePair<int, List<ReaderRow>> window in windows) {
                ct.ThrowIfCancellationRequested();
                yield return ConvertSortedDomChunk(
                    window.Value,
                    window.Key,
                    r1,
                    c1,
                    r2,
                    c2,
                    chunkRows,
                    ct,
                    trackCellPresence);
            }
        }

        private RangeChunk ConvertSortedDomChunk(
            IReadOnlyList<ReaderRow> rows,
            int windowIndex,
            int r1,
            int c1,
            int r2,
            int c2,
            int chunkRows,
            CancellationToken ct,
            bool trackCellPresence) {
            int startRow = r1 + (windowIndex * chunkRows);
            int endRow = Math.Min(startRow + chunkRows - 1, r2);
            int height = endRow - startRow + 1;
            int width = c2 - c1 + 1;
            if (height <= 0 || width <= 0) {
                return new RangeChunk(startRow, 0, c1, width, Array.Empty<object?[]>());
            }

            var values = new object?[height][];
            bool trackStoredValues = NeedsStoredValuePresence(_opt);
            bool[][]? presence = trackCellPresence || trackStoredValues ? new bool[height][] : null;
            for (int i = 0; i < height; i++) {
                values[i] = new object?[width];
                if (presence != null) presence[i] = new bool[width];
            }

            foreach (var row in rows) {
                if (ct.CanBeCanceled) {
                    ct.ThrowIfCancellationRequested();
                }

                int rowIndex = row.Index;
                int rowOffset = rowIndex - startRow;
                if ((uint)rowOffset >= (uint)height) {
                    continue;
                }

                int nextDomColumnIndex = 1;
                foreach (var cell in row.Cells()) {
                    int column = cell.GetColumnIndex(ref nextDomColumnIndex);
                    if (column < c1 || column > c2) {
                        continue;
                    }

                    TryConvertCellForDataReader(cell, out object? value);
                    values[rowOffset][column - c1] = value;
                    if (presence != null) {
                        presence[rowOffset][column - c1] = !trackStoredValues || HasStoredTypedValue(SnapshotCell(cell));
                    }
                }
            }

            return new RangeChunk(startRow, height, c1, width, values) { CellPresence = presence };
        }

        private bool TryConvertCellForDataReader(ReaderCell cell, out object? value) {
            ExcelCellValueType? typeHint = cell.Type;
            cell.GetChildren(out string? formula, out string? cellValue, out _);
            string? rawText = cellValue;
            uint? styleIndex = cell.Style;
            bool canPreserveDateSerial =
                _opt.TreatDatesUsingNumberFormat
                && styleIndex is not null
                && rawText != null
                && typeHint != ExcelCellValueType.SharedString
                && typeHint != ExcelCellValueType.Boolean
                && typeHint != ExcelCellValueType.String
                && typeHint != ExcelCellValueType.InlineString
                && typeHint != ExcelCellValueType.Date
                && (formula == null || _opt.UseCachedFormulaResult);
            if (canPreserveDateSerial
                && Styles.IsDateLike(styleIndex!.Value)
                && (TryParseInvariantDouble(rawText, out double serial)
                    || OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawText, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out serial))) {
                if (_opt.CellValueConverter != null) {
                    var converted = ConvertRaw(SnapshotCell(cell));
                    if (converted.CustomValueHandled) { value = converted.TypedValue; return true; }
                }
                value = new ExcelDataReaderDateSerial(serial, _dateSystem, Styles.IsDateSystemShiftStyle(styleIndex.Value));
                return true;
            }

            return TryConvertCell(cell, out value);
        }

        private object? ConvertRawForDataReader(CellRaw raw) {
            if (_opt.CellValueConverter == null && _opt.TreatDatesUsingNumberFormat
                && (raw.TypeHint == null || raw.TypeHint == ExcelCellValueType.Number)
                && (!raw.HasFormula || _opt.UseCachedFormulaResult)
                && string.IsNullOrEmpty(raw.InlineText)
                && raw.StyleIndex is uint dateStyle && Styles.IsDateLike(dateStyle)
                && raw.RawText != null
                && (TryParseInvariantDouble(raw.RawText, out double rawSerial)
                    || OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(raw.RawText, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out rawSerial))) {
                // Defer date range validation until a date is requested; numeric getters
                // must work even when a date-formatted serial is outside DateTime's range.
                return new ExcelDataReaderDateSerial(rawSerial, _dateSystem, Styles.IsDateSystemShiftStyle(dateStyle));
            }
            raw = ConvertRaw(raw);
            if (!raw.CustomValueHandled && raw.TypedValue is DateTime
                && raw.TypeHint != ExcelCellValueType.Date && raw.StyleIndex is uint style
                && raw.RawText != null && Styles.IsDateLike(style)
                && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(raw.RawText, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out double serial)) {
                return new ExcelDataReaderDateSerial(serial, _dateSystem, Styles.IsDateSystemShiftStyle(style));
            }
            return raw.TypedValue;
        }

        private sealed class ExcelDataReaderDateSerial {
            internal ExcelDataReaderDateSerial(double serial, ExcelDateSystem dateSystem, bool calendarStyle) {
                Serial = serial;
                DateSystem = dateSystem;
                CalendarStyle = calendarStyle;
            }

            internal double Serial { get; }

            private ExcelDateSystem DateSystem { get; }
            private bool CalendarStyle { get; }

            /// <summary>Returns the date, or the serial when no date represents it.</summary>
            internal object MaterializeValue() => ExcelDateSystemConverter.FromSerialOrNumber(Serial, DateSystem, CalendarStyle);
        }

        private sealed partial class ExcelRangeDataReader : DbDataReader, IExcelStoredCellValues, IExcelStoredTextSource {
            /// <inheritdoc />
            public string GetStoredText(int ordinal) {
                EnsureOpenRow();
                object? value = _currentRow![ordinal];
                return value is ExcelDataReaderDateSerial dateSerial
                    ? ExcelStoredText.FromNumber(dateSerial.Serial)
                    : ExcelStoredText.FromValue(value, _dateSystem);
            }

            bool IExcelStoredCellValues.HasStoredValue(int ordinal) {
                if (!_trackStoredValues) return !IsDBNull(ordinal);
                return _currentStoredValues != null && _currentStoredValues[ordinal];
            }
            internal bool IsCellPresent(int ordinal) {
                if (ReferenceEquals(_currentRow, _blankRow)) return false;
                int rowOffset = _nextRow - 1 - (_currentChunk?.StartRow ?? 0);
                return _currentChunk?.CellPresence is not { } presence
                    || (uint)rowOffset < (uint)presence.Length && presence[rowOffset][ordinal];
            }
            private readonly IEnumerator<RangeChunk> _chunks;
            private readonly int _lastRow;
            private readonly int _fieldCount;
            private readonly CancellationToken _ct;
            private CancellationToken _activeReadCancellationToken;
            private readonly CultureInfo _culture;
            private readonly ExcelDateSystem _dateSystem;
            private readonly string[] _columnNames;
            private readonly Type[] _columnTypes;
            private readonly List<object?[]> _prefetchedRows;
            private readonly bool _trackStoredValues;
            private readonly List<bool[]?>? _prefetchedStoredValues;
            private bool[]? _currentStoredValues;
            private readonly object?[] _blankRow;
            private readonly bool _hasRows;
            private Dictionary<string, int>? _ordinals;
            private RangeChunk? _currentChunk;
            private object?[]? _currentRow;
            private int _nextRow;
            private int _prefetchedIndex;
            private bool _closed;
            private bool _disposed;

            internal ExcelRangeDataReader(
                IEnumerable<RangeChunk> chunks,
                int firstRow,
                int lastRow,
                int fieldCount,
                bool headersInFirstRow,
                int schemaSampleRows,
                ExcelReaderOptions options,
                ExcelDateSystem dateSystem,
                CancellationToken ct) {
                _dateSystem = dateSystem;
                _chunks = chunks.GetEnumerator();
                _nextRow = firstRow;
                _lastRow = lastRow;
                _fieldCount = fieldCount;
                _ct = ct;
                _activeReadCancellationToken = ct;
                _culture = options.Culture;
                _blankRow = new object?[fieldCount];
                _trackStoredValues = NeedsStoredValuePresence(options);
                if (_trackStoredValues && schemaSampleRows > 0) _prefetchedStoredValues = new List<bool[]?>();

                object?[]? headerValues = null;
                if (headersInFirstRow) {
                    TryReadLogicalRow(out headerValues);
                }

                _columnNames = headersInFirstRow
                    ? ExcelHeaderNameHelper.BuildUniqueHeaders(fieldCount, c => GetHeaderText(headerValues, c, options.Culture), options.NormalizeHeaders)
                    : CreateGeneratedColumnNames(fieldCount);

                _prefetchedRows = new List<object?[]>(Math.Min(schemaSampleRows, 1024));
                while (_prefetchedRows.Count < schemaSampleRows && TryReadLogicalRow(out var row)) {
                    _prefetchedRows.Add(row);
                    _prefetchedStoredValues?.Add(_currentStoredValues);
                }

                _columnTypes = schemaSampleRows > 0
                    ? InferColumnTypes(_prefetchedRows, fieldCount)
                    : CreateObjectColumnTypes(fieldCount);
                _hasRows = _prefetchedRows.Count > 0 || _nextRow <= _lastRow;
            }

            /// <inheritdoc />
            public override object this[int ordinal] => GetValue(ordinal);

            /// <inheritdoc />
            public override object this[string name] => GetValue(GetOrdinal(name));

            /// <inheritdoc />
            public override int Depth => 0;

            /// <inheritdoc />
            public override int FieldCount => _fieldCount;

            /// <inheritdoc />
            public override bool HasRows => !_closed && _hasRows;

            /// <inheritdoc />
            public override bool IsClosed => _closed;

            /// <inheritdoc />
            public override int RecordsAffected => -1;

            /// <inheritdoc />
            public override bool GetBoolean(int ordinal) {
                object value = GetNonDbNullValue(ordinal);
                return value is bool boolean ? boolean : Convert.ToBoolean(value, _culture);
            }

            /// <inheritdoc />
            public override byte GetByte(int ordinal) =>
                Convert.ToByte(GetNonDbNullValue(ordinal, preserveDateSerial: true), _culture);

            /// <inheritdoc />
            public override long GetBytes(int ordinal, long dataOffset, byte[]? buffer, int bufferOffset, int length) =>
                throw new NotSupportedException("Excel range fields are exposed as scalar values.");

            /// <inheritdoc />
            public override char GetChar(int ordinal) => Convert.ToChar(GetNonDbNullValue(ordinal), _culture);

            /// <inheritdoc />
            public override long GetChars(int ordinal, long dataOffset, char[]? buffer, int bufferOffset, int length) {
                string value = ExcelCellValueText.Format(GetValue(ordinal), _culture);
                if (buffer == null) {
                    return value.Length;
                }

                if (dataOffset >= value.Length || length == 0) {
                    return 0;
                }

                int offset = (int)dataOffset;
                int count = Math.Min(length, value.Length - offset);
                if (count <= 0) {
                    return 0;
                }

                value.CopyTo(offset, buffer, bufferOffset, count);
                return count;
            }

            /// <inheritdoc />
            public override string GetDataTypeName(int ordinal) => GetFieldType(ordinal).Name;

            /// <inheritdoc />
            public override DateTime GetDateTime(int ordinal) =>
                DataReaderDateValue(GetNonDbNullValue(ordinal), _dateSystem, _culture);

            /// <inheritdoc />
            public override decimal GetDecimal(int ordinal) =>
                OfficeDecimalConversion.FromObject(GetNonDbNullValue(ordinal, preserveDateSerial: true), _culture);

            /// <inheritdoc />
            public override double GetDouble(int ordinal) {
                object value = GetNonDbNullValue(ordinal, preserveDateSerial: true);
                return value is double number ? number : OfficeIMO.Core.Internal.OfficeRoundTripText.ToDouble(value, _culture);
            }

            /// <inheritdoc />
            [UnconditionalSuppressMessage("Trimming", "IL2063", Justification = "Excel reader column types are closed scalar conversion tokens; OfficeIMO never activates or reflects over their public members.")]
            [return: DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)]
            public override Type GetFieldType(int ordinal) => _columnTypes[ordinal];

            /// <inheritdoc />
            public override float GetFloat(int ordinal) =>
                OfficeIMO.Core.Internal.OfficeRoundTripText.ToSingle(GetNonDbNullValue(ordinal, preserveDateSerial: true), _culture);

            /// <inheritdoc />
            public override Guid GetGuid(int ordinal) {
                object value = GetNonDbNullValue(ordinal);
                return value is Guid guid ? guid : Guid.Parse(Convert.ToString(value, _culture)!);
            }

            /// <inheritdoc />
            public override short GetInt16(int ordinal) =>
                ConvertDataReaderInt16(GetNonDbNullValue(ordinal, preserveDateSerial: true), _culture);

            /// <inheritdoc />
            public override int GetInt32(int ordinal) {
                object value = GetNonDbNullValue(ordinal, preserveDateSerial: true);
                return ConvertDataReaderInt32(value, _culture);
            }

            /// <inheritdoc />
            public override long GetInt64(int ordinal) =>
                ConvertDataReaderInt64(GetNonDbNullValue(ordinal, preserveDateSerial: true), _culture);

            /// <inheritdoc />
            public override string GetName(int ordinal) => _columnNames[ordinal];

            /// <inheritdoc />
            public override int GetOrdinal(string name) {
                _ordinals ??= CreateOrdinalMap(_columnNames);
                if (_ordinals.TryGetValue(name, out int ordinal)) {
                    return ordinal;
                }

                throw new IndexOutOfRangeException(name);
            }

            /// <inheritdoc />
            public override string GetString(int ordinal) {
                object value = GetNonDbNullValue(ordinal);
                return value is string text ? text : ExcelCellValueText.Format(value, _culture);
            }

            /// <inheritdoc />
            public override object GetValue(int ordinal) {
                EnsureOpenRow();
                object? value = _currentRow![ordinal];
                return ToDataReaderValue(MaterializeDataReaderValue(value));
            }

            /// <inheritdoc />
            public override int GetValues(object[] values) {
                EnsureOpenRow();
                int count = Math.Min(values.Length, _fieldCount);
                for (int i = 0; i < count; i++) {
                    values[i] = ToDataReaderValue(MaterializeDataReaderValue(_currentRow![i]));
                }

                return count;
            }

            /// <inheritdoc />
            public override bool IsDBNull(int ordinal) => GetValue(ordinal) == DBNull.Value;

            /// <inheritdoc />
            public override bool NextResult() => false;

            /// <inheritdoc />
            public override bool Read() => ReadCore(_ct);

            /// <inheritdoc />
            public override Task<bool> ReadAsync(CancellationToken cancellationToken) {
                try {
                    return Task.FromResult(ReadCore(cancellationToken));
                } catch (OperationCanceledException exception) when (exception.CancellationToken.IsCancellationRequested) {
                    return Task.FromCanceled<bool>(exception.CancellationToken);
                } catch (Exception exception) {
                    return Task.FromException<bool>(exception);
                }
            }

            private bool ReadCore(CancellationToken cancellationToken) {
                _ct.ThrowIfCancellationRequested();
                cancellationToken.ThrowIfCancellationRequested();
                _activeReadCancellationToken = cancellationToken;
                try {
                    if (_closed) {
                        return false;
                    }

                    if (_prefetchedIndex < _prefetchedRows.Count) {
                        _currentStoredValues = _prefetchedStoredValues?[_prefetchedIndex];
                        _currentRow = _prefetchedRows[_prefetchedIndex++];
                        return true;
                    }

                    if (TryReadLogicalRow(out var row)) {
                        _currentRow = row;
                        return true;
                    }

                    _currentRow = null;
                    return false;
                } finally {
                    _activeReadCancellationToken = _ct;
                }
            }

            /// <inheritdoc />
            public override void Close() {
                if (_closed) {
                    return;
                }

                _closed = true;
                _currentRow = null;
                _chunks.Dispose();
            }

            /// <inheritdoc />
            [UnconditionalSuppressMessage("Trimming", "IL2111", Justification = "The schema table stores Type values as data and does not reflect over Type.TypeInitializer or other Type members.")]
            public override DataTable GetSchemaTable() =>
                ExcelDataReaderSchemaTable.Create(_fieldCount, GetName, GetFieldType);

            /// <inheritdoc />
            public override IEnumerator GetEnumerator() {
                while (Read()) {
                    yield return this;
                }
            }

            /// <inheritdoc />
            protected override void Dispose(bool disposing) {
                if (disposing && !_disposed) {
                    _disposed = true;
                    Close();
                }

                base.Dispose(disposing);
            }

            private bool TryReadLogicalRow(out object?[] row) {
                _currentStoredValues = null;
                row = Array.Empty<object?>();
                if (_closed || _nextRow > _lastRow) {
                    return false;
                }

                ThrowIfReadCancellationRequested();
                EnsureCurrentChunk();
                if (_currentChunk == null || _nextRow < _currentChunk.StartRow) {
                    row = _blankRow;
                    _nextRow++;
                    return true;
                }

                int offset = _nextRow - _currentChunk.StartRow;
                if ((uint)offset < (uint)_currentChunk.RowCount) {
                    row = NormalizeRow(_currentChunk.Rows[offset], _fieldCount);
                    if (_trackStoredValues) _currentStoredValues = _currentChunk.CellPresence?[offset];
                    _nextRow++;
                    return true;
                }

                row = _blankRow;
                _nextRow++;
                return true;
            }

            private void EnsureCurrentChunk() {
                while (true) {
                    ThrowIfReadCancellationRequested();
                    if (_currentChunk != null && _nextRow < _currentChunk.StartRow + _currentChunk.RowCount) {
                        return;
                    }

                    if (!_chunks.MoveNext()) {
                        _currentChunk = null;
                        return;
                    }

                    ThrowIfReadCancellationRequested();

                    RangeChunk chunk = _chunks.Current;
                    if (chunk.RowCount <= 0 || chunk.StartRow + chunk.RowCount <= _nextRow) {
                        continue;
                    }

                    _currentChunk = chunk;
                    return;
                }
            }

            private void ThrowIfReadCancellationRequested() {
                _ct.ThrowIfCancellationRequested();
                if (_activeReadCancellationToken != _ct) {
                    _activeReadCancellationToken.ThrowIfCancellationRequested();
                }
            }

            private object GetNonDbNullValue(int ordinal, bool preserveDateSerial = false) {
                EnsureOpenRow();
                object? value = _currentRow![ordinal];
                if (value == null || value == DBNull.Value) {
                    throw new InvalidCastException($"Column '{GetName(ordinal)}' contains DBNull.");
                }

                if (value is ExcelDataReaderDateSerial dateSerial) {
                    return preserveDateSerial ? dateSerial.Serial : dateSerial.MaterializeValue();
                }

                return value;
            }

            private void EnsureOpenRow() {
                if (_closed) {
                    throw new InvalidOperationException("The reader is closed.");
                }

                if (_currentRow == null) {
                    throw new InvalidOperationException("The reader is not positioned on a row.");
                }
            }

            private static string? GetHeaderText(object?[]? headerValues, int ordinal, CultureInfo culture) =>
                headerValues != null && ordinal < headerValues.Length
                    ? ExcelCellValueText.FormatHeader(MaterializeDataReaderValue(headerValues[ordinal]), culture) : null;

            private static string[] CreateGeneratedColumnNames(int fieldCount) {
                var names = new string[fieldCount];
                for (int i = 0; i < names.Length; i++) {
                    names[i] = $"Column{i + 1}";
                }

                return names;
            }

            private static Type[] CreateObjectColumnTypes(int fieldCount) {
                var types = new Type[fieldCount];
                for (int i = 0; i < types.Length; i++) {
                    types[i] = typeof(object);
                }

                return types;
            }

            private static Type[] InferColumnTypes(IReadOnlyList<object?[]> rows, int fieldCount) {
                var types = new Type[fieldCount];
                for (int c = 0; c < fieldCount; c++) {
                    Type? inferred = null;
                    for (int r = 0; r < rows.Count; r++) {
                        // A serial without a calendar date reads as its number and is sampled as one.
                        object? value = rows[r][c] is ExcelDataReaderDateSerial dateSerial
                            ? dateSerial.MaterializeValue() is DateTime ? DateTime.MinValue : dateSerial.Serial
                            : rows[r][c];
                        inferred = MergeDataTableColumnType(inferred, value);
                    }

                    types[c] = inferred ?? typeof(object);
                }

                return types;
            }

            private static object? MaterializeDataReaderValue(object? value) =>
                value is ExcelDataReaderDateSerial dateSerial ? dateSerial.MaterializeValue() : value;

            private static object?[] NormalizeRow(object?[] source, int fieldCount) {
                if (source.Length == fieldCount) {
                    return source;
                }

                var values = new object?[fieldCount];
                Array.Copy(source, values, Math.Min(source.Length, values.Length));
                return values;
            }
        }

        /// <summary>Reads a field as a date: a number is a serial in the workbook's date system.</summary>
        internal static DateTime DataReaderDateValue(object value, ExcelDateSystem dateSystem, CultureInfo culture) => value switch {
            DateTime dateTime => dateTime,
            double serial => DataReaderSerialDate(serial, dateSystem),
            decimal serial => DataReaderSerialDate((double)serial, dateSystem),
            _ => Convert.ToDateTime(value, culture)
        };

        private static DateTime DataReaderSerialDate(double serial, ExcelDateSystem dateSystem) =>
            ExcelDateSystemConverter.TryFromSerial(serial, dateSystem, calendarStyle: true, out DateTime value)
                ? value
                : throw new InvalidCastException($"The number {serial.ToString("R", CultureInfo.InvariantCulture)} has no DateTime representation.");

        private static object ToDataReaderValue(object? value)
            => value == null || ReferenceEquals(value, DBNull.Value) ? DBNull.Value
                : value is ExcelDataReaderDateSerial dateSerial ? dateSerial.MaterializeValue() : value;

        private static int CopyDataReaderValues(object?[] row, int fieldCount, object[] values) {
            int count = Math.Min(values.Length, fieldCount);
            if (count == fieldCount) {
                if (fieldCount == 8) {
                    values[0] = ToDataReaderValue(row[0]);
                    values[1] = ToDataReaderValue(row[1]);
                    values[2] = ToDataReaderValue(row[2]);
                    values[3] = ToDataReaderValue(row[3]);
                    values[4] = ToDataReaderValue(row[4]);
                    values[5] = ToDataReaderValue(row[5]);
                    values[6] = ToDataReaderValue(row[6]);
                    values[7] = ToDataReaderValue(row[7]);
                    return count;
                }

                if (fieldCount == 3) {
                    values[0] = ToDataReaderValue(row[0]);
                    values[1] = ToDataReaderValue(row[1]);
                    values[2] = ToDataReaderValue(row[2]);
                    return count;
                }
            }

            for (int i = 0; i < count; i++) {
                values[i] = ToDataReaderValue(row[i]);
            }

            return count;
        }
    }
}
