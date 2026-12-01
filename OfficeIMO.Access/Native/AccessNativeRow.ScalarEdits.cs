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
