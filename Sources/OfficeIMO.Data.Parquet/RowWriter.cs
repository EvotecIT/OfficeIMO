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
    private readonly long _groupBytes;
    private DecodeBudget _budget;
    private int _rows;

    internal RowWriter(ParquetWriter file) {
        _file = file;
        _chunks = file.Leaves.Select(leaf => new ColumnBuffer(leaf)).ToArray();
        _flat = file.Roots.Select(root => root.Children.Length == 0 && !root.Field.IsRepeated ? _chunks[root.LeafIndex] : null).ToArray();
        if (_flat.Any(chunk => chunk == null)) _cells = file.Leaves.Select(_ => new List<Cell>()).ToArray();
        _groupBytes = Math.Min(file.Options.RowGroupBytes, file.Options.MaxBufferedBytes);
        _budget = new DecodeBudget(file.Options.MaxBufferedBytes);
    }

    internal void Append(IReadOnlyList<object?> row) {
        if (row.Count != _flat.Length) throw new ArgumentException("A row does not match the schema width.", nameof(row));
        for (int i = 0; i < row.Count; i++) {
            ColumnBuffer? chunk = _flat[i];
            object? value = row[i];
            if (chunk == null) NestedRows.Write(_file.Roots[i], value, 0, _cells!, _budget, _file.Token);
            else if (value is null || value == DBNull.Value) AddNull(chunk);
            else chunk.AddValue(value);
        }
        EndRow();
    }

    /// <summary>Reads each record with the source's typed getters where the column's type matches, so values are not boxed.</summary>
    internal void AppendAll(DbDataReader source) {
        var parquet = source as ParquetReader;
        var getters = new Getter[_flat.Length];
        for (int i = 0; i < getters.Length; i++) getters[i] = _flat[i] == null ? Getter.Object : ForField(_flat[i]!.Leaf.Field, source.GetFieldType(i));
        while (true) {
            _file.Token.ThrowIfCancellationRequested();
            if (!(parquet != null ? parquet.Read(_file.Token) : source.Read())) break;
            if (source.FieldCount != _flat.Length) throw new InvalidDataException("A row does not match the source column count.");
            for (int i = 0; i < _flat.Length; i++) {
                ColumnBuffer? chunk = _flat[i];
                if (chunk == null) {
                    NestedRows.Write(_file.Roots[i], source.IsDBNull(i) ? null : source.GetValue(i), 0, _cells!, _budget, _file.Token);
                    continue;
                }
                if (source.IsDBNull(i)) {
                    AddNull(chunk);
                    continue;
                }
                switch (getters[i]) {
                    case Getter.Boolean: chunk.AddBoolean(source.GetBoolean(i)); break;
                    case Getter.Int32: chunk.AddInt32(source.GetInt32(i)); break;
                    case Getter.Int64: chunk.AddInt64(source.GetInt64(i)); break;
                    case Getter.Single: chunk.AddSingle(source.GetFloat(i)); break;
                    case Getter.Double: chunk.AddDouble(source.GetDouble(i)); break;
                    case Getter.String: chunk.AddBytes(Wire.Utf8.GetBytes(source.GetString(i))); break;
                    default: chunk.AddValue(source.GetValue(i)); break;
                }
            }
            EndRow();
        }
    }

    internal void Finish() {
        Flush();
        _file.WriteFooter();
    }

    private static void AddNull(ColumnBuffer chunk) {
        if (!chunk.Leaf.Field.IsNullable) throw new ArgumentException($"Required field '{chunk.Leaf.Field.Name}' is null.");
        chunk.AddNull();
    }

    private void EndRow() {
        _rows++;
        long buffered = _file.Options.MaxBufferedBytes - _budget.Remaining;
        foreach (ColumnBuffer chunk in _chunks) buffered += chunk.PlainBytes + chunk.Slots;
        if (buffered > _file.Options.MaxBufferedBytes)
            throw new InvalidOperationException("A Parquet row exceeds the configured buffer limit.");
        if (_rows == _file.Options.RowsPerGroup || buffered >= _groupBytes) Flush();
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
        _budget = new DecodeBudget(_file.Options.MaxBufferedBytes);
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
