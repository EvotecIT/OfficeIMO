using System.Data;

namespace OfficeIMO.Data;

/// <summary>
/// Recognizes readers that type each value rather than each column, as SQLite does: its columns report the type of the
/// first row, and a typed read turns any other value into that type, so 5.25 reads as 5 and text as 0.
/// </summary>
internal static class DataReaderValueTypes {
    /// <summary>
    /// Whether values may have another type than their column reports. SQLite stores integers, floating-point numbers, text
    /// and binary only, so a reader with a column of any other type has fixed column types.
    /// </summary>
    internal static bool VaryByRow(IDataRecord reader) {
        // OfficeIMO's own readers have fixed column types.
        if (reader is IDataReaderMappingMetadata or DataTableReader) return false;
        for (int ordinal = 0; ordinal < reader.FieldCount; ordinal++) {
            Type type = reader.GetFieldType(ordinal);
            if (type != typeof(string) && type != typeof(long) && type != typeof(double) && type != typeof(byte[])) return false;
        }

        return true;
    }

    /// <summary>
    /// Throws when a typed read of the current value, which isn't null, as <paramref name="columnType"/> would change it.
    /// Numbers read as text and whole numbers read as an equal <see cref="double"/> keep their value. Decimals, dates and
    /// other types SQLite doesn't store are left to the reader's own conversion.
    /// </summary>
    internal static void ThrowIfReadChangesValue(IDataRecord reader, int ordinal, Type columnType) {
        Type valueType = reader.GetFieldType(ordinal);
        if (valueType == columnType || KeepsValue(reader, ordinal, valueType, columnType)) return;
        throw new InvalidDataException(
            $"Column '{reader.GetName(ordinal)}' is written as {columnType.Name}, but one of its values is a {valueType.Name} that would change. " +
            "The source gives every value its own type: convert the column in the query, for example with CAST, or choose another type for the column.");
    }

    private static bool KeepsValue(IDataRecord reader, int ordinal, Type valueType, Type columnType) {
        if (columnType == typeof(string)) return valueType != typeof(byte[]);
        if (columnType == typeof(long) || columnType == typeof(byte[])) return false;
        bool integer = valueType == typeof(long);
        if (columnType == typeof(bool)) return integer;
        if (columnType == typeof(double)) return integer && IsExactDouble(reader.GetInt64(ordinal));
        if (columnType == typeof(int)) return integer && reader.GetInt64(ordinal) is >= int.MinValue and <= int.MaxValue;
        if (columnType == typeof(short)) return integer && reader.GetInt64(ordinal) is >= short.MinValue and <= short.MaxValue;
        if (columnType == typeof(byte)) return integer && reader.GetInt64(ordinal) is >= byte.MinValue and <= byte.MaxValue;
        return true;
    }

    // long.MaxValue rounds up to 2^63, which doesn't fit a long, so the range is checked before the cast back.
    private static bool IsExactDouble(long value) => (double)value < 9223372036854775808d && (long)(double)value == value;
}
