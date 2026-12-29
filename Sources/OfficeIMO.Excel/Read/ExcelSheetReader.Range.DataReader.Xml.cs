using System.Collections;
using System.Data;
using System.Data.Common;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Xml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Data-reader projections for <see cref="ExcelSheetReader"/> ranges.
    /// </summary>
    internal sealed partial class ExcelSheetReader {
        private sealed partial class ExcelXmlRangeDataReader : DbDataReader, IDataReaderFastValueSource, IExcelStoredCellValues {
            private readonly ExcelSheetReader _owner;
            private Stream _stream = Stream.Null;
            private XmlReader _reader = null!;
            private WorksheetXmlRowSelector _worksheetRows;
            private XmlDataReaderTextBudget? _xmlTextBudget;
            private ExcelUtf8RangeRowSource? _utf8Source;
            private readonly int _utf8SourceOrdinalOffset;
            private readonly int _firstRow;
            private int _lastRow;
            private readonly int _firstColumn;
            private readonly int _lastColumn;
            private readonly int _fieldCount;
            private readonly long _maximumBufferedCells;
            private readonly bool _trackCellPresence;
            private readonly bool _trackStoredValues;
            private readonly CancellationToken _ct;
            private CancellationToken _activeReadCancellationToken;
            private readonly CultureInfo _culture;
            private readonly string[] _columnNames;
            private readonly Type[] _columnTypes;
            private readonly object?[] _currentValues;
            private readonly bool[] _currentValueLoaded;
            private readonly XmlDataReaderPrimitiveKind[] _currentPrimitiveKinds;
            private readonly double[] _currentDoubleValues;
            private readonly decimal[] _currentDecimalValues;
            private readonly DateTime[] _currentDateTimeValues;
            private readonly bool[] _currentBooleanValues;
            private readonly object?[] _blankRow;
            private readonly bool _hasRows;
            private Dictionary<int, object?[]>? _bufferedRows;
            private Dictionary<int, bool[]>? _bufferedCellPresence;
            private bool[]? _currentCellPresence;
            private Dictionary<string, int>? _ordinals;
            private object?[]? _currentRow;
            // A value read without a mark in the loaded or primitive arrays; the row is then cleared as a whole.
            private bool _hasUnmarkedValue;
            private int _nextLogicalRow;
            private int _nextWorksheetRowIndex = 1;
            private int _pendingRowIndex;
            private int _currentRowDepth;
            private int _currentNextCellColumnIndex = 1;
            private bool _hasPendingRow;
            private bool _currentRowActive;
            private bool _currentRowFinished;
            private bool _currentRowIsBlank;
            private bool _closed;
            private bool _disposed;
            private bool _xmlTextBufferingFailed;

            IDataReaderFastValueSource? IDataReaderFastValueSource.FastValueSource =>
                _utf8Source != null ? this : null;

            internal ExcelXmlRangeDataReader(
                ExcelSheetReader owner,
                int firstRow,
                int firstColumn,
                int lastRow,
                int lastColumn,
                int fieldCount,
                bool headersInFirstRow,
                ExcelReaderOptions options,
                CancellationToken ct,
                ExcelUtf8RangeRowSource? preindexedUtf8Source = null,
                int utf8SourceFirstColumn = 0,
                bool trackCellPresence = false,
                bool rowsAlreadyQualified = false) {
                _owner = owner;
                _firstRow = firstRow;
                _lastRow = lastRow;
                _firstColumn = firstColumn;
                _lastColumn = lastColumn;
                _fieldCount = fieldCount;
                _maximumBufferedCells = options.MaxDataReaderBufferedCells;
                _trackStoredValues = NeedsStoredValuePresence(options);
                _trackCellPresence = trackCellPresence || _trackStoredValues;
                _ct = ct;
                _activeReadCancellationToken = ct;
                _culture = options.Culture;
                _nextLogicalRow = firstRow;
                _currentValues = new object?[fieldCount];
                _currentValueLoaded = new bool[fieldCount];
                _currentPrimitiveKinds = new XmlDataReaderPrimitiveKind[fieldCount];
                _currentDoubleValues = new double[fieldCount];
                _currentDecimalValues = new decimal[fieldCount];
                _currentDateTimeValues = new DateTime[fieldCount];
                _currentBooleanValues = new bool[fieldCount];
                _blankRow = new object?[fieldCount];

                if (preindexedUtf8Source != null) {
                    _utf8Source = preindexedUtf8Source;
                    _utf8SourceOrdinalOffset = firstColumn - utf8SourceFirstColumn;
                } else if (ExcelUtf8RangeRowSource.TryCreate(owner, firstRow, lastRow, firstColumn, fieldCount, ct, out var utf8Source)) {
                    _utf8Source = utf8Source;
                } else if (!owner._allowGeneralProjection && !rowsAlreadyQualified) {
                    throw new XlsxTabularFastPathNotSupportedException(
                        $"Worksheet '{owner._sheetName}' requires the general worksheet projection.");
                } else {
                    OpenXmlRows(options, ct);
                }

                try {
                    if (_trackCellPresence && _utf8Source == null) {
                        _currentCellPresence = new bool[fieldCount];
                    }
                    // XML rows may recur after a dense prefix. Establish ordering before
                    // publishing any values; unsorted input uses the existing cell budget.
                    if (_utf8Source == null && !rowsAlreadyQualified
                        && !owner.RowsAreSortedWithinRangeXmlFast(firstRow, lastRow, ct)) {
                        BufferRemainingRows();
                    }

                    object?[]? headerValues = null;
                    if (headersInFirstRow) {
                        if (TryReadLogicalRow(out headerValues)) {
                            MaterializeAllCurrentRowValues();
                            headerValues = _currentRow;
                        }
                    }

                    _columnNames = headersInFirstRow
                        ? ExcelHeaderNameHelper.BuildUniqueHeaders(fieldCount, c => GetHeaderText(headerValues, c, options.Culture), options.NormalizeHeaders)
                        : CreateGeneratedColumnNames(fieldCount);
                    _columnTypes = CreateObjectColumnTypes(fieldCount);
                    _hasRows = _nextLogicalRow <= _lastRow;
                    ReleaseCurrentValueReferences();
                    _currentRow = null;
                } catch {
                    ReleaseCurrentValueReferences();
                    ReleaseBufferedValueReferences();
                    ReleaseXmlReader();
                    _stream.Dispose();
                    _utf8Source?.Dispose();
                    throw;
                }
            }

            // Kept out of the constructor so that sheets read from their UTF-8 bytes do not load System.Xml.
            private void OpenXmlRows(ExcelReaderOptions options, CancellationToken ct) {
                _stream = _owner.OpenReaderWorksheetStream(ct);
                RewindWorksheetStream(_stream);
                _reader = OpenWorksheetXmlReader(_stream);
                _xmlTextBudget = new XmlDataReaderTextBudget(options.MaxXmlDataReaderBufferedCharacters,
                    ThrowIfReadCancellationRequested);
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

            bool IDataReaderFastValueSource.TryGetUtf8Value(int ordinal, out ArraySegment<byte> value) {
                EnsureOpenRow();
                if ((uint)ordinal >= (uint)_fieldCount) {
                    throw new IndexOutOfRangeException(ordinal.ToString(CultureInfo.InvariantCulture));
                }
                if (!_currentRowIsBlank
                    && _currentRow != null
                    && !_currentValueLoaded[ordinal]
                    && _utf8Source != null) {
                    return _utf8Source.TryGetUtf8Value(ordinal + _utf8SourceOrdinalOffset, out value);
                }

                value = default;
                return false;
            }

            bool IDataReaderFastValueSource.TryGetInt64(int ordinal, out long value) {
                EnsureOpenRow();
                if ((uint)ordinal >= (uint)_fieldCount) {
                    throw new IndexOutOfRangeException(ordinal.ToString(CultureInfo.InvariantCulture));
                }
                if (_currentRowIsBlank || _currentRow == null) {
                    value = default;
                    return false;
                }
                if (TryGetUnloadedInt32(ordinal, out int integer)) {
                    value = integer;
                    return true;
                }
                if (!_currentValueLoaded[ordinal] && _utf8Source != null && !_owner._opt.NumericAsDecimal) {
                    _utf8Source.ReadValue(
                        ordinal + _utf8SourceOrdinalOffset,
                        XmlDataReaderTargetKind.Numeric,
                        out XmlDataReaderPrimitiveKind primitiveKind,
                        out double doubleValue,
                        out _,
                        out _,
                        out _,
                        out _,
                        out object? objectValue);
                    if (primitiveKind == XmlDataReaderPrimitiveKind.Double) {
                        value = OfficeDecimalConversion.ToInt64(doubleValue);
                        return true;
                    }
                    if (objectValue == null || objectValue == DBNull.Value) {
                        value = default;
                        return false;
                    }

                    value = ConvertDataReaderInt64(objectValue, _culture);
                    return true;
                }
                if (IsDBNull(ordinal)) {
                    value = default;
                    return false;
                }

                value = GetInt64(ordinal);
                return true;
            }

            bool IDataReaderFastValueSource.TryGetDouble(int ordinal, out double value) {
                EnsureOpenRow();
                if ((uint)ordinal >= (uint)_fieldCount) {
                    throw new IndexOutOfRangeException(ordinal.ToString(CultureInfo.InvariantCulture));
                }
                if (_currentRowIsBlank || _currentRow == null) {
                    value = default;
                    return false;
                }
                if (TryGetUnloadedNumber(ordinal, out value)) return true;
                if (!_currentValueLoaded[ordinal] && _utf8Source != null && !_owner._opt.NumericAsDecimal) {
                    _utf8Source.ReadValue(
                        ordinal + _utf8SourceOrdinalOffset,
                        XmlDataReaderTargetKind.Numeric,
                        out XmlDataReaderPrimitiveKind primitiveKind,
                        out double doubleValue,
                        out _,
                        out _,
                        out _,
                        out _,
                        out object? objectValue);
                    if (primitiveKind == XmlDataReaderPrimitiveKind.Double) {
                        value = doubleValue;
                        return true;
                    }
                    if (objectValue == null || objectValue == DBNull.Value) {
                        value = default;
                        return false;
                    }

                    value = OfficeIMO.Core.Internal.OfficeRoundTripText.ToDouble(objectValue, _culture);
                    return true;
                }
                if (IsDBNull(ordinal)) {
                    value = default;
                    return false;
                }

                value = GetDouble(ordinal);
                return true;
            }

            bool IDataReaderFastValueSource.TryGetDateTime(int ordinal, out DateTime value) {
                EnsureOpenRow();
                if ((uint)ordinal >= (uint)_fieldCount) {
                    throw new IndexOutOfRangeException(ordinal.ToString(CultureInfo.InvariantCulture));
                }
                if (_currentRowIsBlank || _currentRow == null) {
                    value = default;
                    return false;
                }
                if (TryGetUnloadedDateTime(ordinal, out value)) return true;
                if (!_currentValueLoaded[ordinal] && _utf8Source != null) {
                    _utf8Source.ReadValue(
                        ordinal + _utf8SourceOrdinalOffset,
                        XmlDataReaderTargetKind.DateTime,
                        out XmlDataReaderPrimitiveKind primitiveKind,
                        out _,
                        out DateTime dateTimeValue,
                        out _,
                        out _,
                        out _,
                        out object? objectValue);
                    if (primitiveKind == XmlDataReaderPrimitiveKind.DateTime) {
                        value = dateTimeValue;
                        return true;
                    }
                    if (objectValue == null || objectValue == DBNull.Value) {
                        value = default;
                        return false;
                    }

                    value = objectValue is DateTime dateTime
                        ? dateTime
                        : Convert.ToDateTime(objectValue, _culture);
                    return true;
                }
                if (IsDBNull(ordinal)) {
                    value = default;
                    return false;
                }

                value = GetDateTime(ordinal);
                return true;
            }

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

            private bool ReadCore(CancellationToken cancellationToken) => _utf8Source != null
                ? ReadIndexedCore(cancellationToken)
                : ReadXmlCore(cancellationToken);

            private bool ReadXmlCore(CancellationToken cancellationToken) {
                _ct.ThrowIfCancellationRequested();
                cancellationToken.ThrowIfCancellationRequested();
                _activeReadCancellationToken = cancellationToken;
                try {
                    if (_closed) {
                        return false;
                    }
                    ThrowIfHandoverFailed();
                    CompleteHandover(cancellationToken);
                    ThrowIfXmlTextBufferingFailed();

                    if (TryReadLogicalRow(out var row)) {
                        _currentRow = row;
                        return true;
                    }

                    ReleaseCurrentValueReferences();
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
                ReleaseCurrentValueReferences();
                ReleaseBufferedValueReferences();
                _currentRow = null;
                _currentCellPresence = null;
                _bufferedCellPresence?.Clear();
                _utf8Source?.Dispose();
                ReleaseXmlReader();
                if (!ReferenceEquals(_stream, Stream.Null)) {
                    _stream.Dispose();
                }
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

            bool IExcelStoredCellValues.HasStoredValue(int ordinal) =>
                _trackStoredValues ? IsCellPresent(ordinal) : !IsDBNull(ordinal);

            internal bool IsCellPresent(int ordinal) {
                ThrowIfXmlTextBufferingFailed();
                if (_currentRowIsBlank) return false;
                if (_utf8Source != null) return _utf8Source.IsCellPresent(ordinal + _utf8SourceOrdinalOffset);
                EnsureCurrentValue(ordinal);
                return _currentCellPresence == null || _currentCellPresence[ordinal];
            }

            private bool TryReadLogicalRow(out object?[] row) {
                row = Array.Empty<object?>();
                if (!_closed) ThrowIfOutsideDimension();
                if (_closed || _nextLogicalRow > _lastRow) {
                    return false;
                }

                ThrowIfReadCancellationRequested();
                if (_utf8Source != null) return TryReadIndexedLogicalRow(_activeReadCancellationToken, out row);

                if (_bufferedRows != null) {
                    return TryReadBufferedLogicalRow(out row);
                }

                FinishCurrentRow();
                EnsurePendingRow();
                if (_hasPendingRow && _pendingRowIndex == _nextLogicalRow) {
                    BeginPendingRow();
                    row = _currentValues;
                    _hasPendingRow = false;
                    _nextLogicalRow++;
                    return true;
                }

                if (_hasPendingRow && _pendingRowIndex > _nextLogicalRow) {
                    row = _blankRow;
                    _currentRow = row;
                    _currentRowIsBlank = true;
                    _nextLogicalRow++;
                    return true;
                }

                row = _blankRow;
                _currentRow = row;
                _currentRowIsBlank = true;
                _nextLogicalRow++;
                return true;
            }

            private void EnsurePendingRow() {
                if (_hasPendingRow || _nextLogicalRow > _lastRow) {
                    return;
                }

                while (_reader.Read()) {
                    ThrowIfReadCancellationRequested();

                    if (!_worksheetRows.IsRowElement(_reader)) {
                        continue;
                    }

                    int rowIndex = ParsePositiveIntAttribute(ReadXmlReferenceAttribute(_reader).Text);
                    if (rowIndex <= 0) {
                        rowIndex = _owner.ResolveImplicitXmlRowIndex(_reader, _nextWorksheetRowIndex, _activeReadCancellationToken);
                    }

                    _nextWorksheetRowIndex = rowIndex + 1;
                    if (rowIndex < _firstRow) {
                        SkipXmlElement(_reader, "row");
                        continue;
                    }

                    if (rowIndex < _nextLogicalRow) {
                        SkipXmlElement(_reader, "row");
                        continue;
                    }

                    _pendingRowIndex = rowIndex;
                    _hasPendingRow = true;
                    return;
                }
            }

            private bool TryReadBufferedLogicalRow(out object?[] row) {
                row = Array.Empty<object?>();
                if (_closed || _nextLogicalRow > _lastRow) {
                    return false;
                }

                ReleaseCurrentValueReferences();

                if (_bufferedRows != null && _bufferedRows.TryGetValue(_nextLogicalRow, out var bufferedRow)) {
                    row = bufferedRow;
                    _bufferedRows.Remove(_nextLogicalRow);
                    if (_bufferedCellPresence != null) {
                        _currentCellPresence = _bufferedCellPresence[_nextLogicalRow];
                        _bufferedCellPresence.Remove(_nextLogicalRow);
                    }
                    _currentRowIsBlank = false;
                } else {
                    row = _blankRow;
                    _currentRowIsBlank = true;
                }

                _currentRow = row;
                _currentRowActive = false;
                _currentRowFinished = true;
                _nextLogicalRow++;
                return true;
            }

            private void BeginPendingRow() {
                ReleaseCurrentValueReferences();
                _xmlTextBudget!.Reset();
                if (_currentCellPresence != null) Array.Clear(_currentCellPresence, 0, _currentCellPresence.Length);
                _currentRow = _currentValues;
                _currentRowDepth = _reader.Depth;
                _currentNextCellColumnIndex = 1;
                _currentRowIsBlank = false;
                _currentRowActive = !_reader.IsEmptyElement;
                _currentRowFinished = _reader.IsEmptyElement;
            }

            private void FinishCurrentRow() {
                if (_utf8Source != null) {
                    ReleaseCurrentValueReferences();
                    _currentRowActive = false;
                    _currentRowFinished = true;
                    _currentRow = null;
                    _currentRowIsBlank = false;
                    return;
                }

                if (_currentRowActive && !_currentRowFinished) {
                    SkipXmlElementContent(_reader, _currentRowDepth);
                }

                ReleaseCurrentValueReferences();
                _currentRowActive = false;
                _currentRowFinished = true;
                _currentRow = null;
                _currentRowIsBlank = false;
            }

            private void EnsureCurrentValue(int ordinal, XmlDataReaderTargetKind targetKind = XmlDataReaderTargetKind.None) {
                ThrowIfXmlTextBufferingFailed();
                if ((uint)ordinal >= (uint)_fieldCount) {
                    throw new IndexOutOfRangeException(ordinal.ToString(CultureInfo.InvariantCulture));
                }

                if (_currentRowIsBlank || _currentRow == null) {
                    return;
                }

                if (_currentValueLoaded[ordinal]
                    && (_utf8Source != null || !_currentRowActive || _currentRowFinished)) {
                    return;
                }

                if (_utf8Source != null) {
                    _utf8Source.ReadValue(
                        ordinal + _utf8SourceOrdinalOffset,
                        targetKind,
                        out _currentPrimitiveKinds[ordinal],
                        out _currentDoubleValues[ordinal],
                        out _currentDateTimeValues[ordinal],
                        out _currentBooleanValues[ordinal],
                        out _,
                        out bool deferObjectMaterialization,
                        out _currentValues[ordinal]);
                    _currentValueLoaded[ordinal] = !deferObjectMaterialization;
                    if (deferObjectMaterialization && _currentPrimitiveKinds[ordinal] == XmlDataReaderPrimitiveKind.None) _hasUnmarkedValue = true;
                    if (!deferObjectMaterialization && _owner._opt.NumericAsDecimal
                        && _currentPrimitiveKinds[ordinal] == XmlDataReaderPrimitiveKind.Double
                        && TryConvertExcelNumberToDecimal(_currentDoubleValues[ordinal], out _currentDecimalValues[ordinal])) {
                        _currentPrimitiveKinds[ordinal] = XmlDataReaderPrimitiveKind.Decimal;
                    }
                    return;
                }

                if (!_currentRowActive || _currentRowFinished) {
                    MarkCurrentValueMissing(ordinal);
                    return;
                }

                CompleteCurrentXmlRow();

                if (!_currentValueLoaded[ordinal]) {
                    MarkCurrentValueMissing(ordinal);
                }
            }

            private void MaterializeAllCurrentRowValues() {
                if (_currentRowIsBlank || _currentRow == null) {
                    return;
                }

                if (_utf8Source != null) {
                    for (int i = 0; i < _fieldCount; i++) {
                        EnsureCurrentValue(i);
                    }
                    return;
                }

                CompleteCurrentXmlRow();

                for (int i = 0; i < _currentValueLoaded.Length; i++) {
                    if (!_currentValueLoaded[i]) {
                        MarkCurrentValueMissing(i);
                    }
                }
            }

            private void MarkCurrentValueMissing(int ordinal) {
                _currentValues[ordinal] = null;
                _currentPrimitiveKinds[ordinal] = XmlDataReaderPrimitiveKind.None;
                _currentValueLoaded[ordinal] = true;
            }

            private void BufferRemainingRows() {
                _xmlTextBudget!.Reset();
                _bufferedRows ??= new Dictionary<int, object?[]>();
                if (_trackCellPresence) _bufferedCellPresence ??= new Dictionary<int, bool[]>();
                if (_hasPendingRow) {
                    ReadBufferedRowValues(_pendingRowIndex);
                    _hasPendingRow = false;
                }

                while (_reader.Read()) {
                    ThrowIfReadCancellationRequested();

                    if (!_worksheetRows.IsRowElement(_reader)) {
                        continue;
                    }

                    int rowIndex = ParsePositiveIntAttribute(ReadXmlReferenceAttribute(_reader).Text);
                    if (rowIndex <= 0) {
                        rowIndex = _owner.ResolveImplicitXmlRowIndex(_reader, _nextWorksheetRowIndex, _activeReadCancellationToken);
                    }

                    _nextWorksheetRowIndex = rowIndex + 1;
                    if (rowIndex < _nextLogicalRow) {
                        SkipXmlElement(_reader, "row");
                        continue;
                    }

                    if (rowIndex > _lastRow) {
                        SkipXmlElement(_reader, "row");
                        continue;
                    }

                    ReadBufferedRowValues(rowIndex);
                }
            }

            private void ReadBufferedRowValues(int rowIndex) {
                if (rowIndex < _nextLogicalRow || rowIndex > _lastRow) {
                    SkipXmlElement(_reader, "row");
                    return;
                }

                if (!_bufferedRows!.TryGetValue(rowIndex, out object?[]? values)) {
                    if ((long)_bufferedRows.Count + 1L > _maximumBufferedCells / _fieldCount) {
                        throw ExcelReadLimitFailure.Create(nameof(ExcelReaderOptions.MaxDataReaderBufferedCells), _maximumBufferedCells, $"Range data-reader buffering exceeds {nameof(ExcelReaderOptions.MaxDataReaderBufferedCells)}.");
                    }
                    values = new object?[_fieldCount];
                    _bufferedRows.Add(rowIndex, values);
                    _bufferedCellPresence?.Add(rowIndex, new bool[_fieldCount]);
                }

                // Apply only present cells across every fragment, sharing the
                // aggregate text allowance for all buffered logical rows.
                ReadBufferedXmlRowValues(values, _bufferedCellPresence?[rowIndex]);
            }

            private bool IsCurrentStreamingRow => ReferenceEquals(_currentRow, _currentValues);

            private void EnsureOpenRow() {
                if (_closed) {
                    throw new InvalidOperationException("The reader is closed.");
                }
                ThrowIfXmlTextBufferingFailed();

                if (_currentRow == null) {
                    throw new InvalidOperationException("The reader is not positioned on a row.");
                }
            }

            private void ThrowIfReadCancellationRequested() {
                _ct.ThrowIfCancellationRequested();
                if (_activeReadCancellationToken != _ct) {
                    _activeReadCancellationToken.ThrowIfCancellationRequested();
                }
            }

            private static string? GetHeaderText(object?[]? headerValues, int ordinal, CultureInfo culture) =>
                headerValues != null && ordinal < headerValues.Length
                    ? ExcelCellValueText.FormatHeader(headerValues[ordinal] is ExcelDataReaderDateSerial serial ? serial.MaterializeValue() : headerValues[ordinal], culture) : null;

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

        }
    }
}
