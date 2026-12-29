using System.Collections;
using System.Data;
using System.Data.Common;

namespace OfficeIMO.Data.Parquet;

/// <summary>Reads selected Parquet columns and row groups as forward-only ADO.NET records.</summary>
public sealed class ParquetReader : DbDataReader {
    private readonly Stream _source;
    private readonly Footer _footer;
    private readonly ParquetReaderOptions _options;
    private readonly bool _leaveOpen;
    private readonly SchemaNode[] _columns;
    private readonly int[] _groups;
    private readonly CellSlice[][] _slices;
    private DecodeBudget _total;
    private readonly DecodeBudget _rowTotal;
    private readonly DecodeBudget _rowBudget;
    private readonly CancellationToken _token;
    private ColumnRows?[]? _loaded;
    private object?[]? _current;
    private readonly object?[] _values;
    private readonly ColumnLane[] _lanes;
    private readonly ColumnRows?[] _rowColumns;
    private readonly int[] _valueIndex;
    // Marks a flat numeric or Boolean value that stays in its typed column until GetValue asks for an object.
    private static readonly object Unboxed = new();
    private int _groupIndex;
    private int _row;
    private int _groupRows;
    private bool _closed;

    internal ParquetReader(Stream source, Footer footer, ParquetReaderOptions options, bool leaveOpen, CancellationToken token) {
        _leaveOpen = leaveOpen;
        _source = source;
        _footer = footer;
        _options = options;
        _token = token;
        _total = new DecodeBudget(options.MaxDecompressedBytes);
        _rowTotal = new DecodeBudget(0);
        _rowBudget = new DecodeBudget(options.MaxBufferedBytes, _rowTotal);
        (_columns, _groups) = ParquetSelection.Resolve(footer, options);

        _values = new object?[_columns.Length];
        _lanes = _columns.Select(column => ColumnLanes.For(column, options.TemporalAsInteger)).ToArray();
        _rowColumns = new ColumnRows?[_columns.Length];
        _valueIndex = new int[_columns.Length];
        _slices = _columns.Select(column => new CellSlice[column.Leaves.Length]).ToArray();
        Schema = Array.AsReadOnly(_columns.Select(column => column.Field).ToArray());
        RowGroupRowCounts = Array.AsReadOnly(footer.Groups.Select(group => group.Rows).ToArray());
        HasRows = _groups.Any(index => footer.Groups[index].Rows > 0);
    }

    /// <summary>Gets the schema for the selected columns.</summary>
    public IReadOnlyList<ParquetField> Schema { get; }
    /// <summary>Gets each row group's row count in file order.</summary>
    public IReadOnlyList<long> RowGroupRowCounts { get; }
    /// <summary>Gets the row count of the complete file.</summary>
    public long FileRowCount => _footer.Rows;
    /// <summary>Gets the format version declared in the file metadata.</summary>
    public int FileVersion => _footer.Version;
    /// <summary>Gets the producer identifier, when present.</summary>
    public string? CreatedBy => _footer.CreatedBy;
    /// <summary>Gets the file's key/value metadata.</summary>
    public IReadOnlyDictionary<string, string?> Metadata => _footer.Properties;

    /// <inheritdoc />
    public override bool Read() => Read(_token);

    /// <summary>Moves to the next row and checks cancellation while reading and decoding pages.</summary>
    public bool Read(CancellationToken cancellationToken) {
        if (_closed) throw new InvalidOperationException("The Parquet reader is closed.");
        using var linked = _token.CanBeCanceled && cancellationToken.CanBeCanceled && cancellationToken != _token
            ? CancellationTokenSource.CreateLinkedTokenSource(_token, cancellationToken) : null;
        var token = linked?.Token ?? (cancellationToken.CanBeCanceled ? cancellationToken : _token);
        token.ThrowIfCancellationRequested();
        _current = null;
        while (_row == _groupRows) {
            // Release the finished group before the next one loads, and at the end of the file.
            _loaded = null;
            ReleaseRow();
            if (_groupIndex == _groups.Length) return false;
            Load(_footer.Groups[_groups[_groupIndex]], token);
            _groupIndex++;
            _row = 0;
        }

        // The row array is never handed out, so one array serves every row.
        var values = _values;
        var loaded = _loaded!;
        // The row charges a scratch copy of the running total, which replaces the total only once the whole row decodes.
        _rowTotal.Reset(_total.Remaining);
        _rowBudget.Reset(_options.MaxBufferedBytes);
        for (int i = 0; i < _columns.Length; i++) {
            var column = _columns[i];
            if (_lanes[i] != ColumnLane.Nested) {
                values[i] = ReadFlat(i, column, loaded[column.LeafIndex]!, token);
                continue;
            }
            var leaves = column.Leaves;
            var slices = _slices[i];
            for (int leaf = 0; leaf < leaves.Length; leaf++) slices[leaf] = loaded[leaves[leaf].LeafIndex]!.Row(_row);
            values[i] = NestedRows.Read(column, slices, _options.TemporalAsInteger, _rowBudget, token);
        }
        _total.Reset(_rowTotal.Remaining);
        _current = values;
        _row++;
        return true;
    }

    // Matches NestedRows for an unrepeated top-level leaf: the same charges and conversions, without a slice or a box.
    private object? ReadFlat(int ordinal, SchemaNode column, ColumnRows rows, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        _rowBudget.Charge(64);
        int index = rows.ValueIndex(_row);
        _rowColumns[ordinal] = rows;
        _valueIndex[ordinal] = index;
        if (index < 0) return null;
        switch (_lanes[ordinal]) {
            case ColumnLane.Text:
                _rowBudget.Charge(2L * rows.Values.Bytes(index).Length);
                return rows.Text(index);
            case ColumnLane.Converted:
                return ColumnLanes.Convert(column, rows.Values.Box(index), _options.TemporalAsInteger, _rowBudget);
            default:
                return Unboxed;
        }
    }

    private object? Current(int ordinal) {
        var current = _current ?? throw new InvalidOperationException("The reader is not positioned on a row.");
        return current[ordinal];
    }

    private bool IsTyped(int ordinal, ColumnLane lane) => _lanes[ordinal] == lane && ReferenceEquals(Current(ordinal), Unboxed);

    private void Load(RowGroup group, CancellationToken token) {
        int rows = Wire.Count((ulong)group.Rows, _options.MaxRowsPerGroup);
        var budget = new DecodeBudget(_options.MaxBufferedBytes);
        var remaining = _total.Copy();
        var loaded = new ColumnRows?[group.Columns.Length];
        foreach (var column in _columns) {
            foreach (var leaf in column.Leaves) {
                int i = leaf.LeafIndex;
                loaded[i] = ColumnPages.Read(_source, group.Columns[i], leaf, rows, _options, remaining, budget, token);
            }
        }
        _total = remaining;
        _loaded = loaded;
        _groupRows = rows;
    }

    /// <inheritdoc />
    public override Task<bool> ReadAsync(CancellationToken cancellationToken) {
        try {
            return Task.FromResult(Read(cancellationToken));
        } catch (OperationCanceledException ex) when (ex.CancellationToken.IsCancellationRequested) {
            return Task.FromCanceled<bool>(ex.CancellationToken);
        } catch (Exception ex) {
            return Task.FromException<bool>(ex);
        }
    }

    /// <inheritdoc />
    public override bool NextResult() => false;
    /// <inheritdoc />
    public override int Depth => 0;
    /// <inheritdoc />
    public override int RecordsAffected => -1;
    /// <inheritdoc />
    public override bool IsClosed => _closed;
    /// <inheritdoc />
    public override bool HasRows { get; }
    /// <inheritdoc />
    public override int FieldCount => _columns.Length;
    /// <inheritdoc />
    public override object this[int ordinal] => GetValue(ordinal);
    /// <inheritdoc />
    public override object this[string name] => GetValue(GetOrdinal(name));
    /// <inheritdoc />
    public override string GetName(int ordinal) => Schema[ordinal].Name;
    /// <inheritdoc />
#if NET10_0_OR_GREATER
    [return: System.Diagnostics.CodeAnalysis.DynamicallyAccessedMembers(
        System.Diagnostics.CodeAnalysis.DynamicallyAccessedMemberTypes.PublicProperties |
        System.Diagnostics.CodeAnalysis.DynamicallyAccessedMemberTypes.PublicFields)]
#endif
    public override Type GetFieldType(int ordinal) {
        Type type = Values.ClrType(Schema[ordinal], _options.TemporalAsInteger);
        return _options.WideDecimalAsDecimal && type == typeof(ParquetDecimal) ? typeof(decimal) : type;
    }
    /// <inheritdoc />
    public override string GetDataTypeName(int ordinal) => Schema[ordinal].Type.ToString();
    /// <inheritdoc />
    public override int GetOrdinal(string name) {
        for (int i = 0; i < FieldCount; i++)
            if (string.Equals(name, GetName(i), StringComparison.Ordinal)) return i;
        for (int i = 0; i < FieldCount; i++)
            if (string.Equals(name, GetName(i), StringComparison.OrdinalIgnoreCase)) return i;
        throw new IndexOutOfRangeException(name);
    }

    /// <inheritdoc />
    public override object GetValue(int ordinal) {
        object? value = Current(ordinal);
        if (ReferenceEquals(value, Unboxed)) return _rowColumns[ordinal]!.Values.Box(_valueIndex[ordinal]);
        if (value is ParquetDecimal wide && _options.WideDecimalAsDecimal) return Values.ToDecimal(wide);
        return value ?? DBNull.Value;
    }

    /// <inheritdoc />
    public override int GetValues(object[] values) {
        int count = Math.Min(values.Length, FieldCount);
        for (int i = 0; i < count; i++) values[i] = GetValue(i);
        return count;
    }

    /// <inheritdoc />
    public override bool IsDBNull(int ordinal) => Current(ordinal) is null;
    /// <inheritdoc />
    public override bool GetBoolean(int ordinal) =>
        IsTyped(ordinal, ColumnLane.Boolean) ? _rowColumns[ordinal]!.Values.Boolean(_valueIndex[ordinal]) : (bool)GetValue(ordinal);
    /// <inheritdoc />
    public override byte GetByte(int ordinal) => (byte)GetValue(ordinal);
    /// <inheritdoc />
    public override char GetChar(int ordinal) => (char)GetValue(ordinal);
    /// <inheritdoc />
    public override short GetInt16(int ordinal) => (short)GetValue(ordinal);
    /// <inheritdoc />
    public override int GetInt32(int ordinal) =>
        IsTyped(ordinal, ColumnLane.Int32) ? _rowColumns[ordinal]!.Values.Int32(_valueIndex[ordinal]) : (int)GetValue(ordinal);
    /// <inheritdoc />
    public override long GetInt64(int ordinal) =>
        IsTyped(ordinal, ColumnLane.Int64) ? _rowColumns[ordinal]!.Values.Int64(_valueIndex[ordinal]) : (long)GetValue(ordinal);
    /// <inheritdoc />
    public override float GetFloat(int ordinal) =>
        IsTyped(ordinal, ColumnLane.Single) ? _rowColumns[ordinal]!.Values.Single(_valueIndex[ordinal]) : (float)GetValue(ordinal);
    /// <inheritdoc />
    public override double GetDouble(int ordinal) =>
        IsTyped(ordinal, ColumnLane.Double) ? _rowColumns[ordinal]!.Values.Double(_valueIndex[ordinal]) : (double)GetValue(ordinal);
    /// <summary>Gets a decimal, also from a column declared with more than 28 digits.</summary>
    /// <exception cref="OverflowException">The value has more digits than <see cref="decimal"/> holds.</exception>
    public override decimal GetDecimal(int ordinal) => GetValue(ordinal) switch {
        ParquetDecimal wide => Values.ToDecimal(wide),
        var value => (decimal)value
    };
    /// <inheritdoc />
    public override T GetFieldValue<T>(int ordinal) =>
        typeof(T) == typeof(decimal) ? (T)(object)GetDecimal(ordinal) : base.GetFieldValue<T>(ordinal);
    /// <inheritdoc />
    public override string GetString(int ordinal) => (string)GetValue(ordinal);
    /// <inheritdoc />
    public override Guid GetGuid(int ordinal) => (Guid)GetValue(ordinal);
    /// <inheritdoc />
    public override DateTime GetDateTime(int ordinal) => (DateTime)GetValue(ordinal);

    /// <inheritdoc />
    public override long GetBytes(int ordinal, long dataOffset, byte[]? buffer, int bufferOffset, int length) {
        var value = (byte[])GetValue(ordinal);
        if (buffer == null) return value.Length;
        int count = CopyLength(value.Length, dataOffset, buffer.Length, bufferOffset, length);
        if (count > 0) Buffer.BlockCopy(value, (int)dataOffset, buffer, bufferOffset, count);
        return count;
    }

    /// <inheritdoc />
    public override long GetChars(int ordinal, long dataOffset, char[]? buffer, int bufferOffset, int length) {
        string value = GetString(ordinal);
        if (buffer == null) return value.Length;
        int count = CopyLength(value.Length, dataOffset, buffer.Length, bufferOffset, length);
        if (count > 0) value.CopyTo((int)dataOffset, buffer, bufferOffset, count);
        return count;
    }

    private static int CopyLength(int available, long offset, int bufferSize, int bufferOffset, int requested) {
        if (offset < 0 || bufferOffset < 0 || bufferOffset > bufferSize || requested < 0 || requested > bufferSize - bufferOffset)
            throw new ArgumentOutOfRangeException(nameof(requested));
        return offset >= available ? 0 : Math.Min(requested, available - (int)offset);
    }

    /// <inheritdoc />
#if NET10_0_OR_GREATER
    [System.Diagnostics.CodeAnalysis.UnconditionalSuppressMessage("Trimming", "IL2111",
        Justification = "The schema table stores Type values as data and does not reflect over Type members.")]
#endif
    public override DataTable GetSchemaTable() {
        var table = new DataTable("SchemaTable") { Locale = System.Globalization.CultureInfo.InvariantCulture };
        table.Columns.Add(SchemaTableColumn.ColumnName, typeof(string));
        table.Columns.Add(SchemaTableColumn.ColumnOrdinal, typeof(int));
        table.Columns.Add(SchemaTableColumn.ColumnSize, typeof(int));
        table.Columns.Add(SchemaTableColumn.NumericPrecision, typeof(short));
        table.Columns.Add(SchemaTableColumn.NumericScale, typeof(short));
        table.Columns.Add(SchemaTableColumn.DataType, typeof(Type));
        table.Columns.Add(SchemaTableColumn.AllowDBNull, typeof(bool));
        for (int i = 0; i < FieldCount; i++) {
            ParquetField field = Schema[i];
            bool hasPrecision = field.Type == ParquetType.Decimal && field.Precision <= short.MaxValue && field.Scale <= short.MaxValue;
            // DataTable.Load requires a size for text columns; -1 means no limit.
            table.Rows.Add(GetName(i), i, -1, hasPrecision ? (short)field.Precision : DBNull.Value, hasPrecision ? (short)field.Scale : DBNull.Value,
                GetFieldType(i), field.IsNullable);
        }
        return table;
    }

    /// <inheritdoc />
    public override IEnumerator GetEnumerator() => new DbEnumerator(this, false);

    /// <inheritdoc />
    public override void Close() {
        if (_closed) return;
        _closed = true;
        _current = null;
        _loaded = null;
        ReleaseRow();
        if (!_leaveOpen) _source.Dispose();
    }

    // The reused row arrays and slices reference the group's decoded columns, so they are cleared with it.
    private void ReleaseRow() {
        Array.Clear(_rowColumns, 0, _rowColumns.Length);
        Array.Clear(_values, 0, _values.Length);
        foreach (var slices in _slices) Array.Clear(slices, 0, slices.Length);
    }

    /// <inheritdoc />
    protected override void Dispose(bool disposing) {
        if (disposing) Close();
        base.Dispose(disposing);
    }
}
