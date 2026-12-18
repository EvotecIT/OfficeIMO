namespace OfficeIMO.Data.Parquet;

/// <summary>One column of one row group, decoded with one entry per row.</summary>
/// <typeparam name="T">The column's .NET type, as <see cref="ParquetColumnReader.GetFieldType(int)"/> reports it.</typeparam>
public sealed class ParquetColumn<T> {
    private readonly T?[] _values;
    private readonly bool[]? _validity;

    internal ParquetColumn(string name, T?[] values, bool[]? validity) {
        Name = name;
        _values = values;
        _validity = validity;
    }

    /// <summary>Gets the column name.</summary>
    public string Name { get; }

    /// <summary>Gets the values, one per row. A row without a value holds null for text and binary columns and the
    /// default of <typeparamref name="T"/> for the others; <see cref="IsNull"/> tells them apart.</summary>
    public ReadOnlyMemory<T?> Values => _values;

    /// <summary>Gets, for an optional column, whether each row has a value. Null when the column is required.</summary>
    public ReadOnlyMemory<bool>? Validity => _validity is null ? (ReadOnlyMemory<bool>?)null : _validity;

    /// <summary>The decoded array itself, for the writer.</summary>
    internal T?[] ValueArray => _values;

    /// <summary>The validity array itself, for the writer.</summary>
    internal bool[]? ValidityArray => _validity;

    /// <summary>Gets the row count.</summary>
    public int Count => _values.Length;

    /// <summary>Indicates whether the row has no value.</summary>
    public bool IsNull(int row) => _validity != null && !_validity[row];
}

/// <summary>
/// Reads whole columns of selected row groups into typed arrays. Numbers, Booleans and text are copied straight from
/// the decoded pages without boxing; other logical types are converted per value.
/// </summary>
public sealed class ParquetColumnReader : IDisposable {
    private readonly Stream _source;
    private readonly Footer _footer;
    private readonly ParquetReaderOptions _options;
    private readonly bool _leaveOpen;
    private readonly SchemaNode[] _columns;
    private readonly int[] _groups;
    private readonly DecodeBudget _total;
    private readonly CancellationToken _token;
    private bool _closed;

    internal ParquetColumnReader(Stream source, Footer footer, ParquetReaderOptions options, bool leaveOpen, CancellationToken token) {
        _leaveOpen = leaveOpen;
        _source = source;
        _footer = footer;
        _options = options;
        _token = token;
        _total = new DecodeBudget(options.MaxDecompressedBytes);
        (_columns, _groups) = ParquetSelection.Resolve(footer, options);
        Schema = Array.AsReadOnly(_columns.Select(column => column.Field).ToArray());
        RowGroupRowCounts = Array.AsReadOnly(_groups.Select(index => footer.Groups[index].Rows).ToArray());
    }


    /// <summary>Gets the schema of the selected columns.</summary>
    public IReadOnlyList<ParquetField> Schema { get; }

    /// <summary>Gets the row count of each selected row group, in selection order.</summary>
    public IReadOnlyList<long> RowGroupRowCounts { get; }

    /// <summary>Gets the number of selected row groups.</summary>
    public int RowGroupCount => _groups.Length;

    /// <summary>Gets the .NET type that <see cref="ReadColumn{T}(int, int, CancellationToken)"/> expects for a selected column.</summary>
    public Type GetFieldType(int column) => Values.ClrType(Schema[column], _options.TemporalAsInteger);

    /// <summary>Reads a selected column by name.</summary>
    public ParquetColumn<T> ReadColumn<T>(int rowGroup, string name, CancellationToken cancellationToken = default) {
        for (int i = 0; i < _columns.Length; i++)
            if (string.Equals(_columns[i].Field.Name, name, StringComparison.Ordinal)) return ReadColumn<T>(rowGroup, i, cancellationToken);
        throw new ArgumentException($"Unknown Parquet column '{name}'.", nameof(name));
    }

    /// <summary>
    /// Reads one selected column of one selected row group. <paramref name="rowGroup"/> and <paramref name="column"/>
    /// index the selection. Repeated and nested columns are read with <see cref="ParquetReader"/>.
    /// </summary>
    public ParquetColumn<T> ReadColumn<T>(int rowGroup, int column, CancellationToken cancellationToken = default) {
        if (_closed) throw new ObjectDisposedException(nameof(ParquetColumnReader));
        if (rowGroup < 0 || rowGroup >= _groups.Length) throw new ArgumentOutOfRangeException(nameof(rowGroup));
        if (column < 0 || column >= _columns.Length) throw new ArgumentOutOfRangeException(nameof(column));
        var node = _columns[column];
        var lane = ColumnLanes.For(node, _options.TemporalAsInteger);
        if (lane == ColumnLane.Nested) throw new NotSupportedException($"Parquet column '{node.Field.Name}' is nested or repeated; read it with ParquetReader.");
        if (typeof(T) != GetFieldType(column))
            throw new InvalidCastException($"Parquet column '{node.Field.Name}' reads as {GetFieldType(column)}, not {typeof(T)}.");

        using var linked = _token.CanBeCanceled && cancellationToken.CanBeCanceled && cancellationToken != _token
            ? CancellationTokenSource.CreateLinkedTokenSource(_token, cancellationToken) : null;
        var token = linked?.Token ?? (cancellationToken.CanBeCanceled ? cancellationToken : _token);
        token.ThrowIfCancellationRequested();

        var group = _footer.Groups[_groups[rowGroup]];
        int rows = Wire.Count((ulong)group.Rows, _options.MaxRowsPerGroup);
        var buffered = new DecodeBudget(_options.MaxBufferedBytes);
        var chunk = ColumnPages.Read(_source, group.Columns[node.LeafIndex], node, rows, _options, _total, buffered, token);
        // The arrays handed out are buffered data too: one slot and one validity flag per row.
        buffered.Charge(rows * 9L);

        // A required column stored PLAIN already is the result: the chunk is local, so its array can be handed over.
        if (!node.Field.IsNullable && PlainArray(chunk.Values, lane) is T[] stored && stored.Length == rows)
            return new ParquetColumn<T>(node.Field.Name, stored, null);
        var values = new T?[rows];
        bool[]? validity = node.Field.IsNullable ? new bool[rows] : null;
        Fill(values, validity, chunk, node, lane, buffered, token);
        return new ParquetColumn<T>(node.Field.Name, values, validity);
    }

    private void Fill<T>(T?[] values, bool[]? validity, ColumnRows chunk, SchemaNode node, ColumnLane lane,
        DecodeBudget buffered, CancellationToken token) {
        var stored = chunk.Values;
        switch (values) {
            case int[] ints when lane == ColumnLane.Int32:
                for (int row = 0; row < ints.Length; row++) {
                    if ((row & 4095) == 0) token.ThrowIfCancellationRequested();
                    if (Present(chunk, row, validity) is int index and >= 0) ints[row] = stored.Int32(index);
                }
                return;
            case long[] longs when lane == ColumnLane.Int64:
                for (int row = 0; row < longs.Length; row++) {
                    if ((row & 4095) == 0) token.ThrowIfCancellationRequested();
                    if (Present(chunk, row, validity) is int index and >= 0) longs[row] = stored.Int64(index);
                }
                return;
            case float[] floats when lane == ColumnLane.Single:
                for (int row = 0; row < floats.Length; row++) {
                    if ((row & 4095) == 0) token.ThrowIfCancellationRequested();
                    if (Present(chunk, row, validity) is int index and >= 0) floats[row] = stored.Single(index);
                }
                return;
            case double[] doubles when lane == ColumnLane.Double:
                for (int row = 0; row < doubles.Length; row++) {
                    if ((row & 4095) == 0) token.ThrowIfCancellationRequested();
                    if (Present(chunk, row, validity) is int index and >= 0) doubles[row] = stored.Double(index);
                }
                return;
            case bool[] booleans when lane == ColumnLane.Boolean:
                for (int row = 0; row < booleans.Length; row++) {
                    if ((row & 4095) == 0) token.ThrowIfCancellationRequested();
                    if (Present(chunk, row, validity) is int index and >= 0) booleans[row] = stored.Boolean(index);
                }
                return;
            case string[] texts when lane == ColumnLane.Text:
                for (int row = 0; row < texts.Length; row++) {
                    if ((row & 4095) == 0) token.ThrowIfCancellationRequested();
                    if (Present(chunk, row, validity) is not (int index and >= 0)) continue;
                    // Every row's text counts toward the reader's cumulative limit; the result keeps a decoded
                    // dictionary entry once, which the chunk charges, and each PLAIN value on its own.
                    long size = 2L * stored.Bytes(index).Length;
                    _total.Charge(size);
                    if (!chunk.KeepsText) buffered.Charge(size);
                    texts[row] = chunk.Text(index);
                }
                return;
        }
        for (int row = 0; row < values.Length; row++) {
            if ((row & 4095) == 0) token.ThrowIfCancellationRequested();
            if (Present(chunk, row, validity) is not (int index and >= 0)) continue;
            values[row] = (T)ColumnLanes.Convert(node, stored.Box(index), _options.TemporalAsInteger, buffered, _total);
        }
    }

    private static Array? PlainArray(PhysicalValues stored, ColumnLane lane) => (lane, stored) switch {
        (ColumnLane.Int32, Int32Values plain) => plain.Items,
        (ColumnLane.Int64, Int64Values plain) => plain.Items,
        (ColumnLane.Single, SingleValues plain) => plain.Items,
        (ColumnLane.Double, DoubleValues plain) => plain.Items,
        (ColumnLane.Boolean, BooleanValues plain) => plain.Items,
        _ => null
    };

    private static int Present(ColumnRows chunk, int row, bool[]? validity) {
        int index = chunk.ValueIndex(row);
        if (validity != null) validity[row] = index >= 0;
        return index;
    }

    /// <summary>Closes the reader and, unless it was opened with <c>leaveOpen</c>, its stream.</summary>
    public void Dispose() {
        if (_closed) return;
        _closed = true;
        if (!_leaveOpen) _source.Dispose();
    }
}
