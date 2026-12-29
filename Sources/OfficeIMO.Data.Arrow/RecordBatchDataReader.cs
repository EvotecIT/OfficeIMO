using System.Collections;
using System.Data;
using System.Data.Common;
using System.Diagnostics.CodeAnalysis;
using Apache.Arrow;
using Apache.Arrow.Types;

namespace OfficeIMO.Data.Arrow;

/// <summary>Reads caller-owned Arrow batches of one schema as forward-only ADO.NET rows, holding one batch at a time.</summary>
internal sealed class RecordBatchDataReader : DbDataReader {
    private readonly Schema _schema;
    private readonly RecordBatchColumn[] _columns;
    private readonly IArrowArray?[] _values;
    // Set only for dictionary columns, whose cells point at a value of the batch's dictionary.
    private readonly IArrowArray?[] _indices;
    private IEnumerable<RecordBatch>? _source;
    private IEnumerator<RecordBatch>? _batches;
    private long _batchNumber;
    private int _row = -1;
    private int _rowCount;
    // The decoded text of one cell in the current row, kept while GetChars reads it in chunks.
    private string? _chunkedText;
    private int _chunkedOrdinal;
    private bool _hasRows;
    private bool _closed;

    internal RecordBatchDataReader(IEnumerable<RecordBatch> batches, Schema schema) {
        _schema = schema;
        _columns = RecordBatchColumn.CreateAll(schema);
        _values = new IArrowArray?[_columns.Length];
        _indices = new IArrowArray?[_columns.Length];
        _source = batches;
    }

    public override bool Read() {
        if (_closed) throw new InvalidOperationException("The Arrow batch reader is closed.");
        if (_row + 1 >= _rowCount && !LoadBatch()) return false;
        _chunkedText = null;
        _row++;
        return true;
    }

    /// <summary>Moves to the next batch that has rows and leaves the reader in front of its first row.</summary>
    private bool LoadBatch() {
        // The caller may dispose or reuse a batch as soon as the next one is requested.
        ReleaseBatch();
        if (_source != null) {
            _batches = _source.GetEnumerator();
            _source = null;
        }

        while (_batches != null) {
            if (!_batches.MoveNext()) {
                EndBatches();
                break;
            }

            RecordBatch batch = _batches.Current
                ?? throw new InvalidDataException($"Arrow batch {_batchNumber + 1} is null.");
            _batchNumber++;
            EnsureSchema(batch.Schema);
            if (batch.Length == 0) continue;
            for (int ordinal = 0; ordinal < _columns.Length; ordinal++) {
                IArrowArray array = batch.Column(ordinal);
                if (array is DictionaryArray dictionary) {
                    _indices[ordinal] = dictionary.Indices;
                    array = dictionary.Dictionary;
                }
                _values[ordinal] = array;
            }
            _rowCount = batch.Length;
            _hasRows = true;
            return true;
        }

        return false;
    }

    private void EnsureSchema(Schema schema) {
        if (ReferenceEquals(schema, _schema)) return;
        if (schema.FieldsList.Count != _columns.Length) {
            throw new InvalidDataException(
                $"Arrow batch {_batchNumber} has {schema.FieldsList.Count} columns, but the schema has {_columns.Length}.");
        }

        for (int ordinal = 0; ordinal < _columns.Length; ordinal++) {
            Field field = schema.GetFieldByIndex(ordinal);
            string type = RecordBatchColumn.Describe(field.DataType);
            if (field.Name == _columns[ordinal].Name && type == _columns[ordinal].ArrowTypeName) continue;
            throw new InvalidDataException(
                $"Column {ordinal + 1} of Arrow batch {_batchNumber} is '{field.Name}' ({type}), but the schema has " +
                $"'{_columns[ordinal].Name}' ({_columns[ordinal].ArrowTypeName}).");
        }
    }

    /// <summary>Finds the array and index that hold the current cell, or returns false for a null.</summary>
    private bool TryLocate(int ordinal, out IArrowArray array, out int index) {
        if (_row < 0) throw new InvalidOperationException("The reader is not positioned on a row.");
        array = _values[ordinal]!;
        index = _row;
        if (_indices[ordinal] is { } indices) {
            if (indices.IsNull(_row)) return false;
            index = RecordBatchColumn.ReadDictionaryIndex(indices, _row);
        }
        return !array.IsNull(index);
    }

    private void ReleaseBatch() {
        System.Array.Clear(_values);
        System.Array.Clear(_indices);
        _chunkedText = null;
        _row = -1;
        _rowCount = 0;
    }

    private void EndBatches() {
        IEnumerator<RecordBatch>? batches = _batches;
        _batches = null;
        batches?.Dispose();
    }

    public override bool IsDBNull(int ordinal) => !TryLocate(ordinal, out _, out _);

    public override object GetValue(int ordinal) =>
        TryLocate(ordinal, out IArrowArray array, out int index) ? _columns[ordinal].Read(array, index) : DBNull.Value;

    public override int GetValues(object[] values) {
        ArgumentNullException.ThrowIfNull(values);
        int count = Math.Min(values.Length, FieldCount);
        for (int ordinal = 0; ordinal < count; ordinal++) values[ordinal] = GetValue(ordinal);
        return count;
    }

    public override bool NextResult() => false;
    public override int Depth => 0;
    public override int RecordsAffected => -1;
    public override bool IsClosed => _closed;
    public override int FieldCount => _columns.Length;

    public override bool HasRows {
        get {
            if (!_hasRows && !_closed) LoadBatch();
            return _hasRows;
        }
    }

    public override object this[int ordinal] => GetValue(ordinal);
    public override object this[string name] => GetValue(GetOrdinal(name));
    public override string GetName(int ordinal) => _columns[ordinal].Name;
    public override string GetDataTypeName(int ordinal) => _columns[ordinal].ArrowTypeName;

    [return: DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)]
    public override Type GetFieldType(int ordinal) => _columns[ordinal].ClrType;

    public override int GetOrdinal(string name) {
        int ordinal = System.Array.FindIndex(_columns, column => string.Equals(column.Name, name, StringComparison.Ordinal));
        if (ordinal < 0) ordinal = System.Array.FindIndex(_columns, column => string.Equals(column.Name, name, StringComparison.OrdinalIgnoreCase));
        return ordinal >= 0 ? ordinal : throw new IndexOutOfRangeException(name);
    }

    public override bool GetBoolean(int ordinal) => (bool)GetValue(ordinal);
    public override byte GetByte(int ordinal) => (byte)GetValue(ordinal);
    public override char GetChar(int ordinal) => (char)GetValue(ordinal);
    public override short GetInt16(int ordinal) => (short)GetValue(ordinal);
    public override int GetInt32(int ordinal) => (int)GetValue(ordinal);
    public override long GetInt64(int ordinal) => (long)GetValue(ordinal);
    public override float GetFloat(int ordinal) => (float)GetValue(ordinal);
    public override double GetDouble(int ordinal) => (double)GetValue(ordinal);
    public override decimal GetDecimal(int ordinal) => (decimal)GetValue(ordinal);
    public override string GetString(int ordinal) => (string)GetValue(ordinal);
    public override Guid GetGuid(int ordinal) => (Guid)GetValue(ordinal);
    public override DateTime GetDateTime(int ordinal) => (DateTime)GetValue(ordinal);

    public override long GetBytes(int ordinal, long dataOffset, byte[]? buffer, int bufferOffset, int length) {
        if (!TryLocate(ordinal, out IArrowArray array, out int index) || _columns[ordinal].ClrType != typeof(byte[])) {
            throw new InvalidCastException($"Column '{GetName(ordinal)}' has no binary value in this row.");
        }
        return CopyTo(RecordBatchColumn.Bytes(array, index), dataOffset, buffer, bufferOffset, length);
    }

    public override long GetChars(int ordinal, long dataOffset, char[]? buffer, int bufferOffset, int length) {
        if (_chunkedText == null || _chunkedOrdinal != ordinal) {
            _chunkedText = GetString(ordinal);
            _chunkedOrdinal = ordinal;
        }
        return CopyTo<char>(_chunkedText, dataOffset, buffer, bufferOffset, length);
    }

    private static long CopyTo<T>(ReadOnlySpan<T> value, long offset, T[]? buffer, int bufferOffset, int length) {
        if (buffer == null) return value.Length;
        ArgumentOutOfRangeException.ThrowIfNegative(offset);
        Span<T> target = buffer.AsSpan(bufferOffset, length);
        if (offset >= value.Length) return 0;
        ReadOnlySpan<T> source = value[(int)offset..];
        if (source.Length > target.Length) source = source[..target.Length];
        source.CopyTo(target);
        return source.Length;
    }

    [UnconditionalSuppressMessage("Trimming", "IL2111",
        Justification = "The schema table stores Type values as data and does not reflect over Type members.")]
    public override DataTable GetSchemaTable() {
        var table = new DataTable("SchemaTable") { Locale = System.Globalization.CultureInfo.InvariantCulture };
        table.Columns.Add(SchemaTableColumn.ColumnName, typeof(string));
        table.Columns.Add(SchemaTableColumn.ColumnOrdinal, typeof(int));
        table.Columns.Add(SchemaTableColumn.ColumnSize, typeof(int));
        table.Columns.Add(SchemaTableColumn.DataType, typeof(Type));
        table.Columns.Add(SchemaTableColumn.AllowDBNull, typeof(bool));
        for (int ordinal = 0; ordinal < _columns.Length; ordinal++) {
            // DataTable.Load requires a size for text columns; -1 means no limit.
            table.Rows.Add(GetName(ordinal), ordinal, -1, GetFieldType(ordinal), _schema.GetFieldByIndex(ordinal).IsNullable);
        }
        return table;
    }

    public override IEnumerator GetEnumerator() => new DbEnumerator(this, closeReader: false);

    public override void Close() {
        if (_closed) return;
        _closed = true;
        _source = null;
        ReleaseBatch();
        EndBatches();
    }

    protected override void Dispose(bool disposing) {
        if (disposing) Close();
        base.Dispose(disposing);
    }
}
