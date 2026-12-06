namespace OfficeIMO.Data.Parquet;

/// <summary>
/// Writes a Parquet file one whole column at a time. Each row group is the columns written in schema order, all of
/// the same length; the group is written as soon as its last column arrives. Values are encoded from the typed
/// arrays without boxing. Disposing the writer writes the footer.
/// </summary>
/// <remarks>
/// A column's element type is the one <see cref="ParquetColumnReader.ReadColumn{T}(int, int, CancellationToken)"/>
/// returns for it, or the stored integer count for dates, times and timestamps. Nested columns are written with
/// <see cref="ParquetDocument.Write{T}(Stream, IEnumerable{T}, IReadOnlyList{ParquetField}, Func{T, IReadOnlyList{object?}}, ParquetWriteOptions?, CancellationToken)"/>.
/// </remarks>
public sealed class ParquetColumnWriter : IDisposable {
    private readonly ParquetWriter _file;
    private readonly Stream? _ownedStream;
    private int _next;
    private int _groupRows;
    private bool _failed;
    private bool _disposed;

    internal ParquetColumnWriter(ParquetWriter file, Stream? ownedStream) {
        _file = file;
        _ownedStream = ownedStream;
        Schema = file.Roots.Select(root => root.Field).ToArray();
    }

    /// <summary>Gets the top-level fields, in the order their columns are written.</summary>
    public IReadOnlyList<ParquetField> Schema { get; }

    /// <summary>Gets the number of row groups written so far.</summary>
    public int RowGroupCount { get; private set; }

    /// <summary>Gets the zero-based schema position of the column the next call writes.</summary>
    public int NextColumn => _next;

    /// <summary>Writes the next column of the current row group from a column read with <see cref="ParquetColumnReader"/>.</summary>
    public void WriteColumn<T>(ParquetColumn<T> column, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(column);
        WriteColumn(column.Values, column.Validity, cancellationToken);
    }

    /// <summary>
    /// Writes the next column of the current row group. A null <paramref name="validity"/> treats every value as
    /// present, except null strings and byte arrays; otherwise <c>validity[i]</c> is false for a null row.
    /// </summary>
    public void WriteColumn<T>(T[] values, bool[]? validity = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(values);
        if (_disposed) throw new ObjectDisposedException(nameof(ParquetColumnWriter));
        if (_failed) throw new InvalidOperationException("A previous column failed to write; the Parquet file is incomplete.");
        cancellationToken.ThrowIfCancellationRequested();
        SchemaNode root = _file.Roots[_next];
        ParquetField field = root.Field;
        if (root.Children.Length != 0 || field.IsRepeated)
            throw new NotSupportedException($"Parquet column '{field.Name}' is nested; write it with the row writer.");
        if (typeof(T) != Values.ClrType(field, false) && typeof(T) != Values.ClrType(field, true))
            throw new InvalidCastException($"Parquet column '{field.Name}' is written from {Values.ClrType(field, false)}, not {typeof(T)}.");
        if (validity != null && validity.Length != values.Length)
            throw new ArgumentException("Validity must have one entry per value.", nameof(validity));
        if (values.Length == 0) throw new ArgumentException("A row group needs at least one row.", nameof(values));
        if (_next > 0 && values.Length != _groupRows)
            throw new ArgumentException($"Column '{field.Name}' has {values.Length} rows; this row group has {_groupRows}.", nameof(values));

        var chunk = new ColumnBuffer(root);
        ColumnValues.Fill(chunk, values, validity, cancellationToken);
        try {
            if (_next == 0) {
                _groupRows = values.Length;
                _file.BeginGroup();
            }
            _file.WriteChunk(chunk);
        } catch {
            // Output already written for this file cannot be taken back.
            _failed = true;
            throw;
        }
        if (++_next == _file.Roots.Length) {
            _file.EndGroup(_groupRows);
            RowGroupCount++;
            _next = 0;
        }
    }

    /// <summary>Writes the footer, unless a row group is unfinished or a column failed, and closes a file this writer opened.</summary>
    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        try {
            if (!_failed && _next == 0) _file.WriteFooter();
        } finally {
            _ownedStream?.Dispose();
        }
    }
}

/// <summary>Moves a typed column array into a chunk, adopting it when it already holds the physical values.</summary>
internal static class ColumnValues {
    internal static void Fill<T>(ColumnBuffer chunk, T[] values, bool[]? validity, CancellationToken token) {
        ParquetField field = chunk.Leaf.Field;
        int count = values.Length;
        bool references = !typeof(T).IsValueType;
        int present = 0;
        for (int i = 0; i < count; i++) {
            bool has = validity != null ? validity[i] : !references || values[i] is not null;
            if (!has) continue;
            if (references && values[i] is null) throw new ArgumentException($"Value {i} of column '{field.Name}' is marked present but is null.");
            present++;
        }
        if (present < count && !field.IsNullable) throw new ArgumentException($"Required field '{field.Name}' is null.");

        if (present == count && Identity(field, typeof(T))) {
            chunk.Adopt(values, count, Levels(chunk, count), count);
            return;
        }
        chunk.Reserve(count);
        for (int i = 0; i < count; i++) {
            if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
            bool has = validity != null ? validity[i] : !references || values[i] is not null;
            if (!has) chunk.AddNull();
            else Add(chunk, field, values, i);
        }
    }

    // The array already holds the physical values when no conversion applies to the field.
    private static bool Identity(ParquetField field, Type type) => field.Physical switch {
        0 => type == typeof(bool),
        1 => type == typeof(int) && field.Type is ParquetType.Int32 or ParquetType.Date or ParquetType.TimeMillis,
        2 => type == typeof(long) && field.Type is ParquetType.Int64 or ParquetType.TimeMicros or ParquetType.TimeNanos
            or ParquetType.TimestampMillis or ParquetType.TimestampMicros or ParquetType.TimestampNanos,
        4 => type == typeof(float),
        5 => type == typeof(double),
        _ => false
    };

    private static int[]? Levels(ColumnBuffer chunk, int count) {
        if (chunk.Leaf.Definition == 0) return null;
        var levels = new int[count];
        for (int i = 0; i < count; i++) levels[i] = chunk.Leaf.Definition;
        return levels;
    }

    private static void Add<T>(ColumnBuffer chunk, ParquetField field, T[] values, int i) {
        switch (values) {
            case bool[] booleans: chunk.AddBoolean(booleans[i]); return;
            case int[] ints: chunk.AddInt32(ints[i]); return;
            case long[] longs: chunk.AddInt64(longs[i]); return;
            case float[] singles: chunk.AddSingle(singles[i]); return;
            case double[] doubles: chunk.AddDouble(doubles[i]); return;
            case sbyte[] sbytes: chunk.AddInt32(sbytes[i]); return;
            case short[] shorts: chunk.AddInt32(shorts[i]); return;
            case byte[] bytes: chunk.AddInt32(bytes[i]); return;
            case ushort[] ushorts: chunk.AddInt32(ushorts[i]); return;
            case uint[] uints: chunk.AddInt32(unchecked((int)uints[i])); return;
            case ulong[] ulongs: chunk.AddInt64(unchecked((long)ulongs[i])); return;
            case string[] strings: chunk.AddBytes(Wire.Utf8.GetBytes(strings[i])); return;
            case byte[][] binary: chunk.AddBytes((byte[])binary[i].Clone()); return;
            case DateTime[] dates:
                if (field.Type == ParquetType.Date) chunk.AddInt32(Values.DateDays(dates[i]));
                else chunk.AddInt64(Values.TimestampUnits(field, dates[i]));
                return;
            case TimeSpan[] times:
                long ticks = Values.TimeOfDayTicks(times[i]);
                if (field.Type == ParquetType.TimeMillis) chunk.AddInt32((int)(ticks / TimeSpan.TicksPerMillisecond));
                else chunk.AddInt64(ticks / 10);
                return;
            case decimal[] decimals:
                Values.DecimalParts(decimals[i], out System.Numerics.BigInteger number, out int scale);
                chunk.AddPhysical(Values.EncodeDecimal(field, number, scale));
                return;
            default:
                chunk.AddValue(values[i]!);
                return;
        }
    }
}
