namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>Reads bounded BIFF12 scalar encodings shared by workbook and worksheet records.</summary>
    internal static class XlsbBinaryValueReader {
        /// <summary>Reads a nullable string bounded by the format, and by the caller's string limit when options are given.</summary>
        internal static string? ReadNullableWideString(XlsbBinaryCursor cursor, int formatMaximum, XlsbImportOptions? options = null) {
            ArgumentNullException.ThrowIfNull(cursor);
            ArgumentOutOfRangeException.ThrowIfNegative(formatMaximum);
            uint count = cursor.ReadUInt32();
            if (count == uint.MaxValue) return null;
            if (options != null) cursor.CheckWideString(count, options, formatMaximum);
            else if (count > formatMaximum) throw XlsbBinaryCursor.StringLimit(count, formatMaximum, null);
            int byteCount;
            try {
                byteCount = checked((int)count * 2);
            } catch (OverflowException exception) {
                throw new InvalidDataException("The BIFF12 nullable string length is too large.", exception);
            }
            return Encoding.Unicode.GetString(cursor.ReadBytes(byteCount));
        }

        internal static bool ReadUInt32Boolean(XlsbBinaryCursor cursor, XlsbRecord record, string fieldName) {
            ArgumentNullException.ThrowIfNull(cursor);
            ArgumentNullException.ThrowIfNull(record);
            uint value = cursor.ReadUInt32();
            if (value > 1U) {
                throw new InvalidDataException($"The record at offset {record.Offset} contains invalid Boolean {fieldName} value {value}.");
            }
            return value != 0U;
        }
    }
}
