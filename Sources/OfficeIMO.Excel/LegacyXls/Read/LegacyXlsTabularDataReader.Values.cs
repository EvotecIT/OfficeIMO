using OfficeIMO.Excel.LegacyXls.Projection;
using System.Collections;
using System.Data;
using System.Data.Common;
using System.Diagnostics.CodeAnalysis;

namespace OfficeIMO.Excel.LegacyXls.Read {
    internal sealed partial class LegacyXlsTabularDataReader {
        public override string GetName(int ordinal) {
            ValidateOrdinal(ordinal);
            return _headers[ordinal];
        }

        public override int GetOrdinal(string name) {
            ArgumentNullException.ThrowIfNull(name);
            if (_ordinals.TryGetValue(name, out int ordinal)) return ordinal;
            throw new IndexOutOfRangeException($"Column '{name}' was not found.");
        }

        [UnconditionalSuppressMessage("Trimming", "IL2063", Justification = "XLS column types are returned as DbDataReader schema tokens; OfficeIMO does not activate or reflect over their public members.")]
        [UnconditionalSuppressMessage("Trimming", "IL2073", Justification = "XLS column types are returned as DbDataReader schema tokens; OfficeIMO does not activate or reflect over their public members.")]
        [return: DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)]
        public override Type GetFieldType(int ordinal) {
            ValidateOrdinal(ordinal);
            if (_options.InferSchema) return _columnTypes[ordinal];
            return typeof(object);
        }

        public override string GetDataTypeName(int ordinal) => GetFieldType(ordinal).Name;

        public override object GetValue(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] switch {
                ValueKind.Text or ValueKind.Error => _strings[ordinal]!,
                ValueKind.Number => GetNumericValue(_numbers[ordinal]),
                // A date-formatted serial with no DateTime reads as a double, as in the other formats.
                ValueKind.DatelessSerial => _numbers[ordinal],
                ValueKind.Boolean => _booleans[ordinal],
                ValueKind.Date => _dates[ordinal],
                _ => DBNull.Value
            };
        }

        public override int GetValues(object[] values) {
            ArgumentNullException.ThrowIfNull(values);
            int count = Math.Min(values.Length, FieldCount);
            for (int index = 0; index < count; index++) values[index] = GetValue(index);
            return count;
        }

        public override bool IsDBNull(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] == ValueKind.Empty;
        }

        public override string GetString(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] switch {
                ValueKind.Text or ValueKind.Error => _strings[ordinal]!,
                ValueKind.Number or ValueKind.DatelessSerial => OfficeIMO.Core.Internal.OfficeRoundTripText.Format(_numbers[ordinal], _options.Culture),
                ValueKind.Boolean => _booleans[ordinal].ToString(),
                ValueKind.Date => _dates[ordinal].ToString(_options.Culture),
                _ => throw new InvalidCastException("The XLS cell is blank.")
            };
        }

        /// <summary>XLS stores numbers and dates as binary values, so they return round-trip invariant text.</summary>
        public string GetStoredText(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] switch {
                ValueKind.Text or ValueKind.Error => _strings[ordinal]!,
                ValueKind.Number or ValueKind.Date or ValueKind.DatelessSerial => ExcelStoredText.FromNumber(_numbers[ordinal]),
                ValueKind.Boolean => ExcelStoredText.FromBoolean(_booleans[ordinal]),
                _ => string.Empty
            };
        }

        public override bool GetBoolean(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] == ValueKind.Boolean
                ? _booleans[ordinal]
                : Convert.ToBoolean(GetValue(ordinal), _options.Culture);
        }

        public override byte GetByte(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] is ValueKind.Number or ValueKind.Date or ValueKind.DatelessSerial
                ? Convert.ToByte(_numbers[ordinal])
                : Convert.ToByte(GetValue(ordinal), _options.Culture);
        }

        public override short GetInt16(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] is ValueKind.Number or ValueKind.Date or ValueKind.DatelessSerial
                ? Convert.ToInt16(_numbers[ordinal])
                : Convert.ToInt16(GetValue(ordinal), _options.Culture);
        }

        public override int GetInt32(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] is ValueKind.Number or ValueKind.Date or ValueKind.DatelessSerial
                ? Convert.ToInt32(_numbers[ordinal])
                : Convert.ToInt32(GetValue(ordinal), _options.Culture);
        }

        public override long GetInt64(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] is ValueKind.Number or ValueKind.Date or ValueKind.DatelessSerial
                ? Convert.ToInt64(_numbers[ordinal])
                : Convert.ToInt64(GetValue(ordinal), _options.Culture);
        }

        public override float GetFloat(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] is ValueKind.Number or ValueKind.Date or ValueKind.DatelessSerial
                ? (float)_numbers[ordinal]
                : OfficeIMO.Core.Internal.OfficeRoundTripText.ToSingle(GetValue(ordinal), _options.Culture);
        }

        public override double GetDouble(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] is ValueKind.Number or ValueKind.Date or ValueKind.DatelessSerial
                ? _numbers[ordinal]
                : OfficeIMO.Core.Internal.OfficeRoundTripText.ToDouble(GetValue(ordinal), _options.Culture);
        }

        public override decimal GetDecimal(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            if (_kinds[ordinal] is ValueKind.Number or ValueKind.Date or ValueKind.DatelessSerial) {
                try {
                    return OfficeDecimalConversion.FromDouble(_numbers[ordinal]);
                } catch (OverflowException) {
                    throw new InvalidCastException($"The XLS numeric value '{_numbers[ordinal]}' cannot be represented as decimal.");
                }
            }
            return OfficeDecimalConversion.FromObject(GetValue(ordinal), _options.Culture);
        }

        public override DateTime GetDateTime(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            if (_kinds[ordinal] == ValueKind.Date) return _dates[ordinal];
            // A plain number read as a date is a serial in the workbook's date system.
            if (_kinds[ordinal] == ValueKind.Number) {
                return LegacyXlsDateSerialConverter.TryConvert(_numbers[ordinal], _uses1904DateSystem, out DateTime date)
                    ? date
                    : throw new InvalidCastException($"The XLS number '{_numbers[ordinal].ToString("R", System.Globalization.CultureInfo.InvariantCulture)}' is not a valid Excel date.");
            }

            return Convert.ToDateTime(GetValue(ordinal), _options.Culture);
        }

        public override Guid GetGuid(int ordinal) {
            object value = GetValue(ordinal);
            return value is Guid guid ? guid : Guid.Parse(Convert.ToString(value, _options.Culture)!);
        }

        public override char GetChar(int ordinal) => Convert.ToChar(GetValue(ordinal), _options.Culture);

        public override long GetBytes(int ordinal, long dataOffset, byte[]? buffer, int bufferOffset, int length) {
            if (GetValue(ordinal) is not byte[] bytes) throw new InvalidCastException("The XLS cell does not contain binary data.");
            return CopySegment(bytes, dataOffset, buffer, bufferOffset, length);
        }

        public override long GetChars(int ordinal, long dataOffset, char[]? buffer, int bufferOffset, int length) {
            string value = GetString(ordinal);
            ArgumentOutOfRangeException.ThrowIfNegative(dataOffset);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(dataOffset, value.Length);
            if (buffer == null) return value.Length;
            int sourceOffset = checked((int)dataOffset);
            int count = Math.Min(value.Length - sourceOffset, length);
            value.CopyTo(sourceOffset, buffer, bufferOffset, count);
            return count;
        }

        public override IEnumerator GetEnumerator() => new DbEnumerator(this, closeReader: false);

        [UnconditionalSuppressMessage("Trimming", "IL2111", Justification = "The schema table stores Type values as data and does not reflect over Type members.")]
        public override DataTable GetSchemaTable() =>
            ExcelDataReaderSchemaTable.Create(FieldCount, GetName, GetFieldType);

        private object GetNumericValue(double value) {
            if (_options.NumericAsDecimal && !double.IsNaN(value) && !double.IsInfinity(value)) {
                try {
                    return OfficeDecimalConversion.FromDouble(value);
                } catch (OverflowException) {
                    // Preserve a finite value that decimal cannot represent as double.
                }
            }
            return value;
        }

        private static long CopySegment<T>(T[] source, long dataOffset, T[]? destination, int destinationOffset, int length) {
            ArgumentOutOfRangeException.ThrowIfNegative(dataOffset);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(dataOffset, source.Length);
            if (destination == null) return source.Length;
            int count = Math.Min(source.Length - checked((int)dataOffset), length);
            Array.Copy(source, checked((int)dataOffset), destination, destinationOffset, count);
            return count;
        }
    }
}
