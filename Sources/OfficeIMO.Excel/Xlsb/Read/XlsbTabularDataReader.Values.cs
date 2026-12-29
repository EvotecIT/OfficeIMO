using System.Collections;
using System.Data;
using System.Data.Common;
using System.Diagnostics.CodeAnalysis;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Excel.Xlsb.Read {
    internal sealed partial class XlsbTabularDataReader {
        public override string GetName(int ordinal) {
            ValidateOrdinal(ordinal);
            return _headers[ordinal];
        }

        public override int GetOrdinal(string name) {
            ArgumentNullException.ThrowIfNull(name);

            if (_ordinals.TryGetValue(name, out int ordinal)) {
                return ordinal;
            }

            throw new IndexOutOfRangeException($"Column '{name}' was not found.");
        }

        [UnconditionalSuppressMessage("Trimming", "IL2063", Justification = "XLSB column types are returned as DbDataReader schema tokens; OfficeIMO does not activate or reflect over their public members.")]
        [UnconditionalSuppressMessage("Trimming", "IL2073", Justification = "XLSB column types are returned as DbDataReader schema tokens; OfficeIMO does not activate or reflect over their public members.")]
        [return: DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)]
        public override Type GetFieldType(int ordinal) {
            ValidateOrdinal(ordinal);
            if (_options.InferSchema) {
                return _columnTypes[ordinal];
            }

            return typeof(object);
        }

        public override string GetDataTypeName(int ordinal) => GetFieldType(ordinal).Name;

        public override object GetValue(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] switch {
                XlsbTabularValueKind.Text or XlsbTabularValueKind.Error => GetCanonicalText(ordinal),
                XlsbTabularValueKind.Number => GetNumericValue(_numbers[ordinal]),
                XlsbTabularValueKind.Boolean => _booleans[ordinal],
                XlsbTabularValueKind.Date or XlsbTabularValueKind.Time => ConvertDateOrSerial(_numbers[ordinal], _kinds[ordinal] == XlsbTabularValueKind.Date),
                XlsbTabularValueKind.Custom => _customValues[ordinal] ?? DBNull.Value,
                _ => DBNull.Value
            };
        }

        private object[]? _missingValues;

        public override int GetValues(object[] values) {
            ArgumentNullException.ThrowIfNull(values);

            int count = Math.Min(values.Length, FieldCount);
            // A string[] passed as object[] can't take the DBNull that fills the blanks first.
            if (UsesSparseRows && count > 0 && values.GetType() == typeof(object[])) {
                ValidateReadableOrdinal(0);
                if (_missingValues == null) {
                    _missingValues = new object[FieldCount];
                    _missingValues.AsSpan().Fill(DBNull.Value);
                }
                Array.Copy(_missingValues, values, count);
                for (int ordinal = NextFilledOrdinal(0); ordinal >= 0 && ordinal < count; ordinal = NextFilledOrdinal(ordinal + 1)) {
                    values[ordinal] = GetValue(ordinal);
                }
                return count;
            }
            for (int index = 0; index < count; index++) {
                values[index] = GetValue(index);
            }

            return count;
        }

        public override bool IsDBNull(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] == XlsbTabularValueKind.Empty
                   || _kinds[ordinal] == XlsbTabularValueKind.Custom
                   && IsMissingCustomValue(_customValues[ordinal]);
        }

        public override string GetString(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] switch {
                XlsbTabularValueKind.Text or XlsbTabularValueKind.Error => GetCanonicalText(ordinal),
                XlsbTabularValueKind.Number => OfficeIMO.Core.Internal.OfficeRoundTripText.Format(_numbers[ordinal], _options.Culture),
                XlsbTabularValueKind.Boolean => _booleans[ordinal].ToString(),
                XlsbTabularValueKind.Date or XlsbTabularValueKind.Time => FormatDateOrSerial(_numbers[ordinal], _kinds[ordinal] == XlsbTabularValueKind.Date),
                XlsbTabularValueKind.Custom when !IsMissingCustomValue(_customValues[ordinal]) =>
                    OfficeIMO.OfficeRoundTripNumberText.FormatObject(_customValues[ordinal], _options.Culture)
                    ?? string.Empty,
                _ => throw new InvalidCastException("The XLSB cell is blank.")
            };
        }

        /// <summary>XLSB stores numbers and dates as binary values, so they return round-trip invariant text.</summary>
        public string GetStoredText(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] switch {
                XlsbTabularValueKind.Text or XlsbTabularValueKind.Error => GetCanonicalText(ordinal),
                XlsbTabularValueKind.Number or XlsbTabularValueKind.Date or XlsbTabularValueKind.Time =>
                    ExcelStoredText.FromNumber(_numbers[ordinal]),
                XlsbTabularValueKind.Boolean => ExcelStoredText.FromBoolean(_booleans[ordinal]),
                XlsbTabularValueKind.Custom => ExcelStoredText.FromValue(
                    IsMissingCustomValue(_customValues[ordinal]) ? null : _customValues[ordinal],
                    _uses1904DateSystem ? ExcelDateSystem.NineteenFour : ExcelDateSystem.NineteenHundred),
                _ => string.Empty
            };
        }

        public override bool GetBoolean(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            if (_kinds[ordinal] == XlsbTabularValueKind.Boolean) {
                return _booleans[ordinal];
            }

            return Convert.ToBoolean(GetValue(ordinal), _options.Culture);
        }

        public override byte GetByte(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return IsNumericValueKind(_kinds[ordinal])
                ? Convert.ToByte(_numbers[ordinal])
                : Convert.ToByte(GetValue(ordinal), _options.Culture);
        }

        public override short GetInt16(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return IsNumericValueKind(_kinds[ordinal])
                ? Convert.ToInt16(_numbers[ordinal])
                : Convert.ToInt16(GetValue(ordinal), _options.Culture);
        }

        public override int GetInt32(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return IsNumericValueKind(_kinds[ordinal])
                ? Convert.ToInt32(_numbers[ordinal])
                : Convert.ToInt32(GetValue(ordinal), _options.Culture);
        }

        public override long GetInt64(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return IsNumericValueKind(_kinds[ordinal])
                ? Convert.ToInt64(_numbers[ordinal])
                : Convert.ToInt64(GetValue(ordinal), _options.Culture);
        }

        public override float GetFloat(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return IsNumericValueKind(_kinds[ordinal])
                ? (float)_numbers[ordinal]
                : OfficeIMO.Core.Internal.OfficeRoundTripText.ToSingle(GetValue(ordinal), _options.Culture);
        }

        public override double GetDouble(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return IsNumericValueKind(_kinds[ordinal])
                ? _numbers[ordinal]
                : OfficeIMO.Core.Internal.OfficeRoundTripText.ToDouble(GetValue(ordinal), _options.Culture);
        }

        public override decimal GetDecimal(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            if (IsNumericValueKind(_kinds[ordinal])) {
                if (ExcelDecimalConversion.TryConvertHundredths(_numbers[ordinal], out decimal hundredths)) return hundredths;
                try {
                    return OfficeDecimalConversion.FromDouble(_numbers[ordinal]);
                } catch (OverflowException exception) {
                    throw new InvalidCastException(
                        $"The XLSB numeric value '{_numbers[ordinal]}' cannot be represented as decimal.",
                        exception);
                }
            }

            return OfficeDecimalConversion.FromObject(GetValue(ordinal), _options.Culture);
        }

        public override DateTime GetDateTime(int ordinal) {
            ValidateReadableOrdinal(ordinal);
            return _kinds[ordinal] switch {
                XlsbTabularValueKind.Date or XlsbTabularValueKind.Time => ConvertDate(_numbers[ordinal], _kinds[ordinal] == XlsbTabularValueKind.Date),
                // A plain number read as a date is a serial in the workbook's date system.
                XlsbTabularValueKind.Number => ConvertDate(_numbers[ordinal], true),
                _ => Convert.ToDateTime(GetValue(ordinal), _options.Culture)
            };
        }

        public override Guid GetGuid(int ordinal) {
            object value = GetValue(ordinal);
            return value is Guid guid ? guid : Guid.Parse(Convert.ToString(value, _options.Culture)!);
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static bool IsNumericValueKind(XlsbTabularValueKind kind) =>
            kind == XlsbTabularValueKind.Number
            || kind == XlsbTabularValueKind.Date
            || kind == XlsbTabularValueKind.Time;

        public override char GetChar(int ordinal) => Convert.ToChar(GetValue(ordinal), _options.Culture);

        public override long GetBytes(
            int ordinal,
            long dataOffset,
            byte[]? buffer,
            int bufferOffset,
            int length) {
            if (GetValue(ordinal) is not byte[] bytes) {
                throw new InvalidCastException("The XLSB cell does not contain binary data.");
            }

            return CopySegment(bytes, dataOffset, buffer, bufferOffset, length);
        }

        public override long GetChars(
            int ordinal,
            long dataOffset,
            char[]? buffer,
            int bufferOffset,
            int length) {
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

        [UnconditionalSuppressMessage("Trimming", "IL2111", Justification = "The schema table stores Type values as data and does not reflect over Type.TypeInitializer or other Type members.")]
        public override DataTable GetSchemaTable() =>
            ExcelDataReaderSchemaTable.Create(FieldCount, GetName, GetFieldType);
    }
}
