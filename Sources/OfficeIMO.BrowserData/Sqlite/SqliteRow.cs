namespace OfficeIMO.BrowserData;

/// <summary>One row of a table.</summary>
internal sealed class SqliteRow {
    private readonly SqliteTable _table;
    private readonly byte[] _record;
    private readonly Encoding _encoding;
    // Serial type and start of each stored value.
    private readonly List<(long Type, int Start)> _values = new();

    internal SqliteRow(SqliteTable table, long rowId, byte[] record, Encoding encoding, uint page) {
        (_table, RowId, _record, _encoding) = (table, rowId, record, encoding);
        int position = 0;
        long header = Varint(ref position, page), start = header;
        if (header < position || header > record.Length) throw SqliteDatabase.Damaged(page, "a row has a damaged header");
        while (position < header) {
            long type = Varint(ref position, page), length = Length(type);
            if (length < 0 || start + length > record.Length || position > header) throw SqliteDatabase.Damaged(page, "a row has a damaged header");
            _values.Add((type, (int)start));
            start += length;
        }
    }

    internal long RowId { get; }

    /// <summary>The value as null, <see cref="long"/>, <see cref="double"/>, text or bytes. A column the table doesn't have is null.</summary>
    internal object? Value(string column) => _table.IndexOf(column) is >= 0 and int index ? Value(index) : null;

    internal object? Value(int column) {
        if (column == _table.RowIdColumn) return RowId;
        SqliteColumn described = _table.Columns[column];
        if (described.Position < 0) throw new NotSupportedException($"The column '{described.Name}' of '{_table.Name}' is calculated and not stored.");
        // A column added later is missing from the rows that were there before.
        if (described.Position >= _values.Count) return described.Default;
        object? value = Stored(described.Position);
        // Whole numbers in a REAL column are stored as integers to save space.
        return described.Affinity == SqliteAffinity.Real && value is long whole ? (double)whole : value;
    }

    internal long? Integer(string column) => Value(column) switch {
        long whole => whole,
        double number when number >= long.MinValue && number < long.MaxValue && Math.Floor(number) == number => (long)number,
        _ => null
    };

    internal double? Real(string column) => Value(column) switch {
        double number => number,
        long whole => whole,
        _ => null
    };

    internal string? Text(string column) => Value(column) as string;

    private object? Stored(int index) {
        (long type, int start) = _values[index];
        switch (type) {
            case 0: return null;
            case 7:
                double number = BitConverter.Int64BitsToDouble(Whole(start, 8));
                return double.IsNaN(number) ? null : number;
            case 8: return 0L;
            case 9: return 1L;
            case < 7: return Whole(start, (int)Length(type));
        }
        int length = (int)Length(type);
        if (type % 2 == 1) return _encoding.GetString(_record, start, length);
        var bytes = new byte[length];
        Buffer.BlockCopy(_record, start, bytes, 0, length);
        return bytes;
    }

    private long Whole(int start, int length) {
        long value = (sbyte)_record[start];
        for (int index = 1; index < length; index++) value = value << 8 | _record[start + index];
        return value;
    }

    // Types 10 and 11 are reserved.
    private static long Length(long type) => type switch {
        >= 12 => (type - 12) / 2,
        >= 0 and <= 4 => type,
        5 => 6,
        6 or 7 => 8,
        8 or 9 => 0,
        _ => -1
    };

    private long Varint(ref int position, uint page) {
        long value = 0;
        for (int index = 0; index < 9; index++) {
            if (position >= _record.Length) throw SqliteDatabase.Damaged(page, "a row has a damaged header");
            byte part = _record[position++];
            if (index == 8) return value << 8 | part;
            value = value << 7 | (long)(part & 0x7F);
            if (part < 0x80) break;
        }
        return value;
    }
}
