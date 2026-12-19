namespace OfficeIMO.Data.Parquet;

/// <summary>
/// Writes a Parquet file one whole column at a time. Each row group is the columns written in schema order, all of
/// the same length; the group is written as soon as its last column arrives. Values are encoded from the typed
/// arrays without boxing. <see cref="Complete"/> writes the footer and returns the report; disposing an uncompleted writer
/// writes the footer too, unless a row group is unfinished or a column failed.
/// </summary>
/// <remarks>
/// A column's element type is the one <see cref="ParquetColumnReader.ReadColumn{T}(int, int, CancellationToken)"/>
/// returns for it, or the stored integer count for dates, times and timestamps. Nested columns are written with
/// <see cref="ParquetFile.Write{T}(Stream, IEnumerable{T}, IReadOnlyList{ParquetField}, Func{T, IReadOnlyList{object?}}, ParquetWriterOptions?, CancellationToken)"/>.
/// </remarks>
public sealed class ParquetColumnWriter : IDisposable {
    private readonly ParquetWriter _file;
    private readonly Stream? _ownedStream;
    private readonly string? _path;
    private readonly Action<bool>? _closed;
    private readonly OfficeIMO.Core.Internal.OfficeSaveReport _saved = new("Parquet");
    private OfficeConversionReport? _report;
    private int _next;
    private int _groupRows;
    private bool _failed;
    private bool _disposed;

    /// <summary><paramref name="closed"/> runs after the owned stream closes and is told whether the file is complete.</summary>
    internal ParquetColumnWriter(ParquetWriter file, Stream? ownedStream, string? path, Action<bool>? closed = null) {
        _file = file;
        _ownedStream = ownedStream;
        _path = path;
        _closed = closed;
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
        WriteColumn(column.ValueArray, column.ValidityArray, cancellationToken);
    }

    /// <summary>
    /// Writes the next column of the current row group. A null <paramref name="validity"/> treats every value as
    /// present, except null strings and byte arrays; otherwise <c>validity[i]</c> is false for a null row.
    /// </summary>
    public void WriteColumn<T>(T[] values, bool[]? validity = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(values);
        if (_disposed) throw new ObjectDisposedException(nameof(ParquetColumnWriter));
        if (_failed) throw new InvalidOperationException("A previous column failed to write; the Parquet file is incomplete.");
        CancellationToken fileToken = _file.Token;
        using var linked = fileToken.CanBeCanceled && cancellationToken.CanBeCanceled && cancellationToken != fileToken
            ? CancellationTokenSource.CreateLinkedTokenSource(fileToken, cancellationToken) : null;
        CancellationToken token = linked?.Token ?? (cancellationToken.CanBeCanceled ? cancellationToken : fileToken);
        token.ThrowIfCancellationRequested();
        SchemaNode root = _file.Roots[_next];
        ParquetField field = root.Field;
        if (root.Children.Length != 0 || field.IsRepeated)
            throw new NotSupportedException($"Parquet column '{field.Name}' is nested; write it with the row writer.");
        if (typeof(T) != Values.ClrType(field, false) && typeof(T) != Values.ClrType(field, true))
            throw new InvalidCastException($"Parquet column '{field.Name}' is written from {Values.ClrType(field, false)}, not {typeof(T)}.");
        if (validity != null && validity.Length != values.Length)
            throw new ArgumentException("Validity must have one entry per value.", nameof(validity));
        if (values.Length == 0) throw new ArgumentException("A row group needs at least one row.", nameof(values));
        if (_next == 0 && values.Length > _file.Options.RowsPerGroup)
            throw new ArgumentException($"A row group can hold at most {_file.Options.RowsPerGroup} rows.", nameof(values));
        if (_next > 0 && values.Length != _groupRows)
            throw new ArgumentException($"Column '{field.Name}' has {values.Length} rows; this row group has {_groupRows}.", nameof(values));

        var chunk = new ColumnBuffer(root);
        ColumnValues.Fill(chunk, values, validity, _file.Options.MaxBufferedBytes, token);
        try {
            if (_next == 0) {
                _groupRows = values.Length;
                _file.BeginGroup();
            }
            _file.WriteChunk(chunk, token);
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

    /// <summary>Writes the footer and publishes a file this writer opened. Calling it again returns the same report.</summary>
    /// <param name="cancellationToken">Cancels before the footer is written.</param>
    /// <returns>The number of rows written and, for a file, its path.</returns>
    /// <exception cref="InvalidOperationException">A row group is unfinished or a column failed; the file is not published.</exception>
    public OfficeConversionReport Complete(CancellationToken cancellationToken = default) {
        if (_report != null) return _report;
        if (_disposed) throw new ObjectDisposedException(nameof(ParquetColumnWriter));
        if (_failed) throw new InvalidOperationException("A previous column failed to write; the Parquet file is incomplete.");
        if (_next != 0) throw new InvalidOperationException($"The row group is unfinished: column {_next} of {_file.Roots.Length} is next.");
        cancellationToken.ThrowIfCancellationRequested();
        Close(writeFooter: true);
        _report = _path == null ? _saved.ToStream("Parquet", _file.Rows) : _saved.ToPath(_path, _file.Rows);
        return _report;
    }

    /// <summary>
    /// Completes an uncompleted writer, unless a row group is unfinished or a column failed, and publishes a complete file this
    /// writer opened.
    /// </summary>
    public void Dispose() => Close(!_failed && _next == 0);

    private void Close(bool writeFooter) {
        if (_disposed) return;
        _disposed = true;
        bool complete = false;
        try {
            if (writeFooter) {
                _file.WriteFooter();
                complete = true;
            }
        } finally {
            try {
                _ownedStream?.Dispose();
            } catch {
                complete = false;
                throw;
            } finally {
                _closed?.Invoke(complete);
            }
        }
    }
}

/// <summary>Moves a typed column array into a chunk, adopting it when it already holds the physical values.</summary>
internal static class ColumnValues {
    /// <summary>
    /// Fills the chunk, failing once its converted values would pass <paramref name="limit"/>, before the rest of the
    /// column is converted.
    /// </summary>
    internal static void Fill<T>(ColumnBuffer chunk, T[] values, bool[]? validity, long limit, CancellationToken token) {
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
        // Each slot costs its levels and a value slot; text and binary values add their bytes as they are converted.
        long slotCost = (chunk.Leaf.Definition > 0 ? 4 : 0) + (chunk.Physical switch { 0 => 1, 1 or 4 => 4, 2 or 5 => 8, _ => 8 });
        if ((long)count * slotCost > limit) throw BufferLimit(field);
        chunk.Reserve(count);
        bool sized = chunk.Physical is 3 or 6 or 7;
        for (int i = 0; i < count; i++) {
            if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
            bool has = validity != null ? validity[i] : !references || values[i] is not null;
            if (!has) chunk.AddNull();
            else Add(chunk, field, values, i);
            if (sized && (long)count * slotCost + chunk.PlainBytes > limit) throw BufferLimit(field);
        }
    }

    private static OfficeLimitExceededException BufferLimit(ParquetField field) =>
        new(OfficeLimitOwners.Parquet, nameof(ParquetWriterOptions.MaxBufferedBytes), null, message: $"Parquet column '{field.Name}' exceeds the configured buffer limit.");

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
            // The runtime lets a byte[] match sbyte[] and a ushort[] match short[], so the element type decides.
            case sbyte[] sbytes when typeof(T) == typeof(sbyte): chunk.AddInt32(sbytes[i]); return;
            case short[] shorts when typeof(T) == typeof(short): chunk.AddInt32(shorts[i]); return;
            case byte[] bytes when typeof(T) == typeof(byte): chunk.AddInt32(bytes[i]); return;
            case ushort[] ushorts when typeof(T) == typeof(ushort): chunk.AddInt32(ushorts[i]); return;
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
