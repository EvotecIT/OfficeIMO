using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeRow {
        internal void ValidateScalarEditLayout(int fixedWidth) {
            if (_fieldStart != 2 || _columnCount != _table.Columns.Count)
                throw new NotSupportedException("The edited native record does not contain the current field layout.");
            int fixedEnd = checked(_fieldStart + fixedWidth);
            if (fixedEnd > _valuesEnd) throw new InvalidDataException("Native Access fixed fields overlap the row directory.");
            if (_table.MaxVariableColumns == 0) return;

            int previous = fixedEnd;
            for (int index = 0; index <= _variableCount; index++) {
                int position = _data.Length - _nullBytes - 4 - index * 2;
                int offset = U16(_data, position);
                if (offset < previous || offset > _valuesEnd)
                    throw new InvalidDataException("Native Access variable fields overlap fixed fields or the row directory.");
                previous = offset;
            }
        }

        // A newly added nullable field has a clear presence bit. Shift variable
        // offsets by the added fixed bytes without decoding or recoding their payloads.
        internal byte[] ExtendLayout(int fixedWidth, int extraFixed, bool variable) {
            ValidateScalarEditLayout(fixedWidth);
            int start = 2 + fixedWidth;
            if (_variableCount != _table.MaxVariableColumns ||
                (_variableCount == 0 ? _valuesEnd != start : U16(_data, _data.Length - _nullBytes - 4) != start ||
                    U16(_data, _valuesEnd) != _valuesEnd))
                throw new NotSupportedException("The existing row has a sparse or padded field layout.");
            int variables = _variableCount + (variable ? 1 : 0);
            int maskBytes = (_columnCount + 8) / 8;
            int length = _valuesEnd + extraFixed + (variables == 0 ? 0 : 4 + 2 * variables) + maskBytes;
            if (length > 4060) throw new NotSupportedException("The new column would exceed the native row capacity.");
            byte[] row = new byte[length];
            void Put(int offset, int number) { row[offset] = (byte)number; row[offset + 1] = (byte)(number >> 8); }
            Put(0, _columnCount + 1);
            for (int i = 2; i < start; i++) row[i] = _data[i];
            for (int i = start; i < _valuesEnd; i++) row[i + extraFixed] = _data[i];
            int mask = length - maskBytes;
            if (variables != 0) {
                Put(mask - 2, variables);
                for (int i = 0; i <= variables; i++) {
                    int oldOffset = i < _variableCount ? U16(_data, _data.Length - _nullBytes - 4 - 2 * i) : _valuesEnd;
                    Put(mask - 4 - 2 * i, oldOffset + extraFixed);
                }
            }
            for (int i = 0; i < _nullBytes; i++) row[mask + i] = _data[_data.Length - _nullBytes + i];
            row[mask + _columnCount / 8] &= (byte)~(1 << (_columnCount % 8));
            return row;
        }

        internal int Length => _data.Length;

        internal int ScalarPayloadGrowth(AccessNativeColumn column, int length) =>
            column.Variable ? checked(length - Payload(column).Length) : 0;

        /// <summary>Changes one scalar and its presence bit while retaining the other stored field bytes.</summary>
        internal byte[] EditScalarPayload(AccessNativeColumn column, byte[]? payload, bool present) {
            if (column.Variable && column.VariableIndex >= _variableCount)
                throw new NotSupportedException("The edited native record does not contain this variable field layout.");

            byte[] updated = column.Type == 1 || (payload == null && !column.Variable)
                ? _data.ToArray()
                : ReplaceFieldBytes(column, payload ?? Array.Empty<byte>());
            int maskOffset = updated.Length - _nullBytes + column.Number / 8;
            int bit = 1 << (column.Number % 8);
            updated[maskOffset] = (byte)(present ? updated[maskOffset] | bit : updated[maskOffset] & ~bit);
            return updated;
        }
    }
}
