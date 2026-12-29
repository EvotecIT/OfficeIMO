using System.Collections;
using System.Data;
using System.Data.Common;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using OfficeIMO.Data;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Adds bounded schema inference and sampled-row replay to a forward-only Excel reader.
    /// </summary>
    internal sealed partial class ExcelSchemaInferenceDataReader : DbDataReader, IExcelStoredTextSource, IExcelStoredCellValues {
        private readonly DbDataReader _inner;
        private readonly List<ExcelSampledRow> _sampledRows;
        private readonly Type[] _columnTypes;
        private readonly CultureInfo _culture;
        private readonly ExcelDateSystem _dateSystem;
        private readonly CancellationToken _cancellationToken;
        private int _sampleIndex;
        // Sampling leaves the inner reader on its last sampled row, which nobody has asked for yet.
        private bool _innerHoldsSample;
        private ExcelSampledRow _sampledCurrentRow;
        private bool _closed;
        private bool _disposed;
        partial void SetUtf8TextCursor(bool hasCurrentRow);

        private ExcelSchemaInferenceDataReader(
            DbDataReader inner,
            int schemaSampleRows,
            int maximumSchemaSampleRows,
            long maximumBufferedCells,
            CultureInfo culture,
            ExcelDateSystem dateSystem,
            CancellationToken cancellationToken,
            bool tracksStoredCells) {
            _inner = inner;
            _culture = culture;
            _dateSystem = dateSystem;
            _cancellationToken = cancellationToken;

            int fieldCount = inner.FieldCount;
            if (maximumSchemaSampleRows < 0 || maximumBufferedCells <= 0L) {
                throw new InvalidOperationException("Excel data-reader safety limits must be positive.");
            }
            if (schemaSampleRows > maximumSchemaSampleRows) {
                throw new ArgumentOutOfRangeException(
                    nameof(schemaSampleRows),
                    $"Schema sample row count exceeds {maximumSchemaSampleRows}.");
            }

            _sampledRows = new List<ExcelSampledRow>(Math.Min(schemaSampleRows, 1024));
            long bufferedCells = 0;
            object[]? values = null;
            var storedCells = tracksStoredCells && inner is IExcelStoredCellValues ? new List<int>() : null;
            while (_sampledRows.Count < schemaSampleRows && inner.Read()) {
                cancellationToken.ThrowIfCancellationRequested();
                // A wide row counts what it keeps, once that is known; a narrow one is refused before its values are read.
                if (fieldCount < ExcelSparseRowSlots.MinimumFields) CountBufferedCells(ref bufferedCells, fieldCount, maximumBufferedCells);

                values ??= new object[fieldCount];
                inner.GetValues(values);
                for (int ordinal = 0; ordinal < fieldCount; ordinal++) {
                    if (values[ordinal] is DateTime) {
                        values[ordinal] = DataReaderMappingValue.Read(inner, ordinal, typeof(double))!;
                    }
                }
                if (storedCells != null) {
                    storedCells.Clear();
                    for (int ordinal = 0; ordinal < fieldCount; ordinal++) {
                        if (((IExcelStoredCellValues)inner).HasStoredValue(ordinal)) storedCells.Add(ordinal);
                    }
                }
                ExcelSampledRow row = ExcelSampledRow.Create(values, storedCells?.ToArray(), out bool copied);
                if (fieldCount >= ExcelSparseRowSlots.MinimumFields) {
                    CountBufferedCells(ref bufferedCells, Math.Max(1, Math.Max(row.StoredCount, storedCells?.Count ?? 0)), maximumBufferedCells);
                }
                _sampledRows.Add(row);
                if (!copied) values = null;
            }

            _innerHoldsSample = _sampledRows.Count > 0;
            _columnTypes = InferColumnTypes(_sampledRows, fieldCount);
        }

        private static void CountBufferedCells(ref long buffered, int cells, long maximum) {
            buffered = checked(buffered + cells);
            if (buffered > maximum) {
                throw ExcelReadLimitFailure.Create(nameof(ExcelReaderOptions.MaxDataReaderBufferedCells), maximum,
                    $"Range data-reader buffering exceeds {nameof(ExcelReaderOptions.MaxDataReaderBufferedCells)}.");
            }
        }

        internal static DbDataReader Create(
            DbDataReader inner,
            int schemaSampleRows,
            int maximumSchemaSampleRows,
            long maximumBufferedCells,
            CultureInfo culture,
            ExcelDateSystem dateSystem,
            CancellationToken cancellationToken,
            bool tracksStoredCells = false) {
            try {
                return new ExcelSchemaInferenceDataReader(
                    inner,
                    schemaSampleRows,
                    maximumSchemaSampleRows,
                    maximumBufferedCells,
                    culture,
                    dateSystem,
                    cancellationToken,
                    tracksStoredCells);
            } catch {
                inner.Dispose();
                throw;
            }
        }

        public override object this[int ordinal] => GetValue(ordinal);

        public override object this[string name] => GetValue(GetOrdinal(name));

        public override int Depth => 0;

        public override int FieldCount => _inner.FieldCount;

        public override bool HasRows => !_closed && (_sampledRows.Count > 0 || _inner.HasRows);

        public override bool IsClosed => _closed;

        public override int RecordsAffected => -1;

        public override bool GetBoolean(int ordinal) => IsSampledRow
            ? Convert.ToBoolean(GetNonDbNullValue(ordinal), _culture)
            : _inner.GetBoolean(ordinal);

        public override byte GetByte(int ordinal) => IsSampledRow
            ? Convert.ToByte(GetNonDbNullValue(ordinal, preserveSerial: true), _culture)
            : _inner.GetByte(ordinal);

        public override long GetBytes(
            int ordinal,
            long dataOffset,
            byte[]? buffer,
            int bufferOffset,
            int length) =>
            throw new NotSupportedException("Excel range fields are exposed as scalar values.");

        public override char GetChar(int ordinal) => IsSampledRow
            ? Convert.ToChar(GetNonDbNullValue(ordinal), _culture)
            : _inner.GetChar(ordinal);

        public override long GetChars(
            int ordinal,
            long dataOffset,
            char[]? buffer,
            int bufferOffset,
            int length) {
            string value = ExcelCellValueText.Format(GetValue(ordinal), _culture);
            if (buffer == null) {
                return value.Length;
            }
            if (dataOffset >= value.Length || length == 0) {
                return 0;
            }

            int count = Math.Min(length, value.Length - checked((int)dataOffset));
            value.CopyTo(checked((int)dataOffset), buffer, bufferOffset, count);
            return count;
        }

        public override string GetDataTypeName(int ordinal) => GetFieldType(ordinal).Name;

        public override DateTime GetDateTime(int ordinal) => IsSampledRow
            ? ExcelSheetReader.DataReaderDateValue(GetNonDbNullValue(ordinal), _dateSystem, _culture)
            : _inner.GetDateTime(ordinal);

        public override decimal GetDecimal(int ordinal) => IsSampledRow
            ? OfficeDecimalConversion.FromObject(GetNonDbNullValue(ordinal, preserveSerial: true), _culture)
            : _inner.GetDecimal(ordinal);

        public override double GetDouble(int ordinal) => IsSampledRow
            ? OfficeIMO.Core.Internal.OfficeRoundTripText.ToDouble(GetNonDbNullValue(ordinal, preserveSerial: true), _culture)
            : _inner.GetDouble(ordinal);

        [UnconditionalSuppressMessage("Trimming", "IL2063", Justification = "Inferred Excel column types are closed scalar conversion tokens; OfficeIMO never activates or reflects over their public members.")]
        [return: DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)]
        public override Type GetFieldType(int ordinal) => _columnTypes[ordinal];

        public override float GetFloat(int ordinal) => IsSampledRow
            ? OfficeIMO.Core.Internal.OfficeRoundTripText.ToSingle(GetNonDbNullValue(ordinal, preserveSerial: true), _culture)
            : _inner.GetFloat(ordinal);

        public override Guid GetGuid(int ordinal) {
            if (!IsSampledRow) {
                return _inner.GetGuid(ordinal);
            }

            object value = GetNonDbNullValue(ordinal);
            return value is Guid guid ? guid : Guid.Parse(Convert.ToString(value, _culture)!);
        }

        public override short GetInt16(int ordinal) => IsSampledRow
            ? (short)OfficeDecimalConversion.ChangeType(GetNonDbNullValue(ordinal, preserveSerial: true), typeof(short), _culture)!
            : _inner.GetInt16(ordinal);

        public override int GetInt32(int ordinal) => IsSampledRow
            ? (int)OfficeDecimalConversion.ChangeType(GetNonDbNullValue(ordinal, preserveSerial: true), typeof(int), _culture)!
            : _inner.GetInt32(ordinal);

        public override long GetInt64(int ordinal) => IsSampledRow
            ? (long)OfficeDecimalConversion.ChangeType(GetNonDbNullValue(ordinal, preserveSerial: true), typeof(long), _culture)!
            : _inner.GetInt64(ordinal);

        public override string GetName(int ordinal) => _inner.GetName(ordinal);

        public override int GetOrdinal(string name) => _inner.GetOrdinal(name);

        public override string GetString(int ordinal) => IsSampledRow
            ? ExcelCellValueText.Format(GetNonDbNullValue(ordinal), _culture)
            : _inner.GetString(ordinal);

        /// <summary>
        /// Replayed sample rows hold converted values, so their numbers return round-trip invariant text and their dates
        /// the serial number; later rows come from the worksheet reader's stored text.
        /// </summary>
        public string GetStoredText(int ordinal) {
            if (!IsSampledRow) {
                return _inner is IExcelStoredTextSource source
                    ? source.GetStoredText(ordinal)
                    : throw new NotSupportedException("The worksheet reader does not expose stored text.");
            }

            object value = _sampledCurrentRow[ordinal];
            return value is DataReaderMappingValue serial
                ? ExcelStoredText.FromValue(serial.Numeric, _dateSystem)
                : ExcelStoredText.FromValue(value, _dateSystem);
        }

        public override object GetValue(int ordinal) => IsSampledRow
            ? MaterializeSampleValue(_sampledCurrentRow[ordinal])
            : _inner.GetValue(ordinal);

        public override int GetValues(object[] values) {
            if (!IsSampledRow) {
                return _inner.GetValues(values);
            }

            int count = Math.Min(values.Length, FieldCount);
            if (_sampledCurrentRow.StoredCount < FieldCount) values.AsSpan(0, count).Fill(DBNull.Value);
            for (int index = 0; index < _sampledCurrentRow.StoredCount; index++) {
                int ordinal = _sampledCurrentRow.StoredOrdinal(index);
                if (ordinal >= count) break;
                values[ordinal] = MaterializeSampleValue(_sampledCurrentRow.StoredValue(index));
            }
            return count;
        }

        public override bool IsDBNull(int ordinal) {
            // Owned batches already qualify scalar payloads, including date conversion.
            // Keep their live null checks in the inner reader without boxing values.
            if (_usesOwnedMappingRows && !IsSampledRow) return _inner.IsDBNull(ordinal);
            object value = GetValue(ordinal);
            return value == null || ReferenceEquals(value, DBNull.Value);
        }

        public override bool NextResult() => false;

        public override bool Read() {
            SetUtf8TextCursor(false);
            if (_closed) {
                return false;
            }
            if (_sampleIndex < _sampledRows.Count) {
                _cancellationToken.ThrowIfCancellationRequested();
                _sampledCurrentRow = _sampledRows[_sampleIndex++];
                SetUtf8TextCursor(true);
                return true;
            }

            _sampledCurrentRow = default;
            _innerHoldsSample = false;
            bool hasCurrentRow = !_mappingReplayOnly && _inner.Read();
            SetUtf8TextCursor(hasCurrentRow);
            return hasCurrentRow;
        }

        public override async Task<bool> ReadAsync(CancellationToken cancellationToken) {
            SetUtf8TextCursor(false);
            if (_closed) {
                return false;
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (_sampleIndex < _sampledRows.Count) {
                _cancellationToken.ThrowIfCancellationRequested();
                _sampledCurrentRow = _sampledRows[_sampleIndex++];
                SetUtf8TextCursor(true);
                return true;
            }

            _sampledCurrentRow = default;
            _innerHoldsSample = false;
            bool hasCurrentRow = !_mappingReplayOnly && await _inner.ReadAsync(cancellationToken).ConfigureAwait(false);
            SetUtf8TextCursor(hasCurrentRow);
            return hasCurrentRow;
        }

        public override void Close() {
            if (_closed) {
                return;
            }

            _closed = true;
            SetUtf8TextCursor(false);
            _sampledCurrentRow = default;
            _inner.Close();
        }

        [UnconditionalSuppressMessage("Trimming", "IL2111", Justification = "The schema table stores Type values as data and does not reflect over Type.TypeInitializer or other Type members.")]
        public override DataTable GetSchemaTable() =>
            ExcelDataReaderSchemaTable.Create(FieldCount, GetName, GetFieldType);

        public override IEnumerator GetEnumerator() {
            while (Read()) {
                yield return this;
            }
        }

        protected override void Dispose(bool disposing) {
            if (disposing && !_disposed) {
                _disposed = true;
                Close();
                _inner.Dispose();
            }

            base.Dispose(disposing);
        }

        private bool IsSampledRow {
            get {
                if (!_sampledCurrentRow.IsEmpty) return true;
                if (_innerHoldsSample && !_closed) throw new InvalidOperationException("The reader is not positioned on a row.");
                return false;
            }
        }

        bool IExcelStoredCellValues.HasStoredValue(int ordinal) {
            if (IsSampledRow) return _sampledCurrentRow.HasStoredCell(ordinal);
            return _inner is IExcelStoredCellValues stored ? stored.HasStoredValue(ordinal) : !IsDBNull(ordinal);
        }

        private object GetNonDbNullValue(int ordinal, bool preserveSerial = false) {
            object value = IsSampledRow ? _sampledCurrentRow[ordinal] : _inner.GetValue(ordinal);
            if (value is DataReaderMappingValue serial) value = preserveSerial ? serial.Numeric : serial.Original;
            if (value == null || ReferenceEquals(value, DBNull.Value)) {
                throw new InvalidCastException($"Column '{GetName(ordinal)}' contains DBNull.");
            }

            return value;
        }

        private static Type[] InferColumnTypes(List<ExcelSampledRow> rows, int fieldCount) {
            var types = new Type?[fieldCount];
            foreach (ExcelSampledRow row in rows) {
                for (int index = 0; index < row.StoredCount; index++) {
                    ref Type? type = ref types[row.StoredOrdinal(index)];
                    if (type != typeof(object)) type = ExcelSheetReader.MergeDataTableColumnType(type, MaterializeSampleValue(row.StoredValue(index)));
                }
            }

            for (int column = 0; column < fieldCount; column++) types[column] ??= typeof(object);
            return types!;
        }

        private static object MaterializeSampleValue(object value) => value is DataReaderMappingValue serial ? serial.Original : value;
    }
}
