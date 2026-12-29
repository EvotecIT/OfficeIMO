using System.Data.Common;

namespace OfficeIMO.Data.Parquet;

/// <summary>
/// Buffers rows into typed column chunks and closes a row group at its row count or buffered size. Top-level
/// primitive columns go straight into their chunk; nested columns are decomposed into levels first.
/// </summary>
internal sealed class RowWriter {
    private readonly ParquetWriter _file;
    private readonly ColumnBuffer[] _chunks;
    private readonly List<Cell>[]? _cells;
    private readonly ColumnBuffer?[] _flat;
    // Which chunks belong to top-level primitive columns, which hold exactly one slot per row.
    private readonly bool[] _flatChunk;
    private readonly long _groupBytes;
    // Each row's nested values are converted against the whole buffer limit, so a row that only overflows the
    // current group still converts and can move to the next one; _nested sums what the group's rows took.
    private readonly DecodeBudget _rowBudget;
    private long _nested;
    private int _rows;
    private long _buffered;
    // Where each chunk and cell list stood before the current row, so a row that overflows the group can move on.
    private readonly (int Slots, int Count, long PlainBytes)[] _marks;
    private readonly int[]? _cellMarks;

    internal RowWriter(ParquetWriter file) {
        _file = file;
        _chunks = file.Leaves.Select(leaf => new ColumnBuffer(leaf)).ToArray();
        _flat = file.Roots.Select(root => root.Children.Length == 0 && !root.Field.IsRepeated ? _chunks[root.LeafIndex] : null).ToArray();
        _flatChunk = _chunks.Select(chunk => _flat.Contains(chunk)).ToArray();
        if (_flat.Any(chunk => chunk == null)) _cells = file.Leaves.Select(_ => new List<Cell>()).ToArray();
        _groupBytes = Math.Min(file.Options.RowGroupBytes, file.Options.MaxBufferedBytes);
        _rowBudget = new DecodeBudget(file.Options.MaxBufferedBytes);
        _marks = new (int, int, long)[_chunks.Length];
        if (_cells != null) _cellMarks = new int[_cells.Length];
    }

    internal void Append(IReadOnlyList<object?> row) {
        if (row.Count != _flat.Length) throw new ArgumentException("A row does not match the schema width.", nameof(row));
        Mark();
        AddValues(row);
        MoveIfOverflowing();
        EndRow();
    }

    private void AddValues(IReadOnlyList<object?> row) {
        _rowBudget.Reset(_file.Options.MaxBufferedBytes);
        for (int i = 0; i < row.Count; i++) {
            ColumnBuffer? chunk = _flat[i];
            object? value = row[i];
            if (chunk == null) NestedRows.Write(_file.Roots[i], value, 0, _cells!, _rowBudget, _file.Token);
            else if (value is null || value == DBNull.Value) AddNull(chunk);
            else chunk.AddValue(value);
        }
    }

    /// <summary>Reads each record with the source's typed getters where the column's type matches, so values are not boxed.</summary>
    internal void AppendAll(DbDataReader source) {
        var parquet = source as ParquetReader;
        var getters = new Getter[_flat.Length];
        // A source that types each value, as SQLite does, is read as the field's type once the value is known to keep it.
        Type?[]? checkedTypes = parquet == null && DataReaderValueTypes.VaryByRow(source) ? new Type?[_flat.Length] : null;
        for (int i = 0; i < getters.Length; i++) {
            if (_flat[i] == null) continue;
            ParquetField field = _flat[i]!.Leaf.Field;
            if (checkedTypes != null) checkedTypes[i] = CheckedType(field.Type);
            getters[i] = ForField(field, checkedTypes?[i] ?? source.GetFieldType(i));
        }
        while (true) {
            _file.Token.ThrowIfCancellationRequested();
            if (!(parquet != null ? parquet.Read(_file.Token) : source.Read())) break;
            if (source.FieldCount != _flat.Length) throw new InvalidDataException("A row does not match the source column count.");
            Mark();
            AddValues(source, getters, checkedTypes);
            MoveIfOverflowing();
            EndRow();
        }
    }

    private void AddValues(DbDataReader source, Getter[] getters, Type?[]? checkedTypes) {
        _rowBudget.Reset(_file.Options.MaxBufferedBytes);
        for (int i = 0; i < _flat.Length; i++) {
            ColumnBuffer? chunk = _flat[i];
            if (chunk == null) {
                NestedRows.Write(_file.Roots[i], source.IsDBNull(i) ? null : source.GetValue(i), 0, _cells!, _rowBudget, _file.Token);
                continue;
            }
            if (source.IsDBNull(i)) {
                AddNull(chunk);
                continue;
            }
            if (checkedTypes?[i] is Type type) DataReaderValueTypes.ThrowIfReadChangesValue(source, i, type);
            switch (getters[i]) {
                case Getter.Boolean: chunk.AddBoolean(source.GetBoolean(i)); break;
                case Getter.Int32: chunk.AddInt32(source.GetInt32(i)); break;
                case Getter.Int64: chunk.AddInt64(source.GetInt64(i)); break;
                case Getter.Single: chunk.AddSingle(source.GetFloat(i)); break;
                case Getter.Double: chunk.AddDouble(source.GetDouble(i)); break;
                case Getter.String: chunk.AddBytes(Wire.Utf8.GetBytes(source.GetString(i))); break;
                default: chunk.AddValue(checkedTypes == null ? source.GetValue(i) : Convert(source, i, chunk.Leaf.Field.Type)); break;
            }
        }
    }

    private static Type? CheckedType(ParquetType type) => type switch {
        ParquetType.Boolean => typeof(bool),
        ParquetType.Int32 => typeof(int),
        ParquetType.Int64 => typeof(long),
        ParquetType.Double => typeof(double),
        ParquetType.String => typeof(string),
        ParquetType.Binary => typeof(byte[]),
        _ => null
    };

    /// <summary>
    /// Reads a decimal or date, which SQLite stores as a number or text, through the source's own conversion. A whole
    /// number for a timestamp is its stored count.
    /// </summary>
    private static object Convert(DbDataReader source, int ordinal, ParquetType type) => type switch {
        ParquetType.Decimal => source.GetDecimal(ordinal),
        ParquetType.TimestampMillis or ParquetType.TimestampMicros when source.GetFieldType(ordinal) == typeof(long) => source.GetInt64(ordinal),
        ParquetType.Date or ParquetType.TimestampMillis or ParquetType.TimestampMicros => source.GetDateTime(ordinal),
        _ => source.GetValue(ordinal)
    };

    internal void Finish() {
        Flush();
        _file.WriteFooter();
    }

    private static void AddNull(ColumnBuffer chunk) {
        if (!chunk.Leaf.Field.IsNullable) throw new ArgumentException($"Required field '{chunk.Leaf.Field.Name}' is null.");
        chunk.AddNull();
    }

    // After a row's values are added: a row that takes the group past the buffer limit is taken out with the values
    // it was converted to, the rows before it are written as a group, and the row starts the next group. The source
    // is read once, so single-pass sequences and sequential-access readers keep their values.
    private void MoveIfOverflowing() {
        long rowNested = _file.Options.MaxBufferedBytes - _rowBudget.Remaining;
        _nested += rowNested;
        _buffered = Buffered();
        if (_rows == 0 || _buffered <= _file.Options.MaxBufferedBytes) return;
        var flat = new object?[_chunks.Length];
        for (int i = 0; i < _chunks.Length; i++) {
            if (_flatChunk[i] && _chunks[i].Count > _marks[i].Count) flat[i] = _chunks[i].Box(_marks[i].Count);
        }
        List<Cell>[]? cells = _cells?.Select((list, i) => list.GetRange(_cellMarks![i], list.Count - _cellMarks[i])).ToArray();
        Rewind();
        Flush();
        for (int i = 0; i < _chunks.Length; i++) {
            if (!_flatChunk[i]) continue;
            if (flat[i] is object value) _chunks[i].AddPhysical(value);
            else _chunks[i].AddNull();
        }
        if (cells != null) for (int i = 0; i < cells.Length; i++) _cells![i].AddRange(cells[i]);
        _nested = rowNested;
        _buffered = Buffered();
    }

    // Only a row too large for an empty group can still be over the limit here.
    private void EndRow() {
        if (_rows == 0) _buffered = Buffered();
        _rows++;
        if (_buffered > _file.Options.MaxBufferedBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Parquet, "MaxBufferedBytes", _file.Options.MaxBufferedBytes, message: "A Parquet row exceeds the configured buffer limit.");
        if (_rows == _file.Options.RowsPerGroup || _buffered >= _groupBytes) Flush();
    }

    private long Buffered() {
        long buffered = _nested;
        foreach (ColumnBuffer chunk in _chunks) buffered += chunk.PlainBytes + chunk.Slots;
        return buffered;
    }

    private void Mark() {
        for (int i = 0; i < _chunks.Length; i++) _marks[i] = (_chunks[i].Slots, _chunks[i].Count, _chunks[i].PlainBytes);
        if (_cells != null) for (int i = 0; i < _cells.Length; i++) _cellMarks![i] = _cells[i].Count;
    }

    private void Rewind() {
        for (int i = 0; i < _chunks.Length; i++) _chunks[i].Truncate(_marks[i].Slots, _marks[i].Count, _marks[i].PlainBytes);
        if (_cells != null) for (int i = 0; i < _cells.Length; i++) _cells[i].RemoveRange(_cellMarks![i], _cells[i].Count - _cellMarks[i]);
    }

    private void Flush() {
        if (_rows == 0) return;
        _file.BeginGroup();
        for (int i = 0; i < _chunks.Length; i++) {
            ColumnBuffer chunk = _chunks[i];
            if (_cells != null && _cells[i].Count > 0) {
                chunk.AddCells(_cells[i]);
                _cells[i].Clear();
            }
            _file.WriteChunk(chunk);
            chunk.Clear();
        }
        _file.EndGroup(_rows);
        _rows = 0;
        _nested = 0;
    }

    private enum Getter { Object, Boolean, Int32, Int64, Single, Double, String }

    private static Getter ForField(ParquetField field, Type source) => field.Type switch {
        ParquetType.Boolean when source == typeof(bool) => Getter.Boolean,
        ParquetType.Int32 when source == typeof(int) => Getter.Int32,
        ParquetType.Int64 when source == typeof(long) => Getter.Int64,
        ParquetType.Single when source == typeof(float) => Getter.Single,
        ParquetType.Double when source == typeof(double) => Getter.Double,
        ParquetType.String when source == typeof(string) => Getter.String,
        _ => Getter.Object
    };
}
