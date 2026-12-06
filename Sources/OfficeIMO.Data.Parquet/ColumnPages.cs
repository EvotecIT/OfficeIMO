namespace OfficeIMO.Data.Parquet;

internal readonly struct Cell {
    internal readonly int Repetition;
    internal readonly int Definition;
    internal readonly object? Value;

    internal Cell(int repetition, int definition, object? value) {
        Repetition = repetition;
        Definition = definition;
        Value = value;
    }
}

/// <summary>
/// One column chunk after decoding: typed values plus the levels that place them in rows. Required columns keep no
/// definition levels and unrepeated columns no repetition levels or row starts, because every cell is then one row.
/// </summary>
internal sealed class ColumnRows {
    private readonly int _maxDefinition;
    private readonly int _maxRepetition;
    private readonly int _rows;
    private readonly int _physical;
    private readonly int[]? _starts;
    private int[]? _definitions;
    private int[]? _repetitions;
    private int[]? _valueIndex;
    private readonly List<PhysicalValues> _pages = new();
    private string?[]? _dictionaryText;
    private int _cells;
    private int _row;
    private int _present;

    internal ColumnRows(SchemaNode leaf, int rowCount) {
        _maxDefinition = leaf.Definition;
        _maxRepetition = leaf.Repetition;
        _rows = rowCount;
        _physical = leaf.Field.Physical;
        if (_maxRepetition > 0) _starts = new int[rowCount + 1];
        if (_maxDefinition > 0) {
            _definitions = new int[rowCount];
            _valueIndex = new int[rowCount];
        }
        if (_maxRepetition > 0) _repetitions = new int[rowCount];
    }

    internal PhysicalValues Values { get; private set; } = null!;

    internal void AddPage(int[] repetitions, int[] definitions, PhysicalValues values, CancellationToken token) {
        if (_starts == null) {
            AddUnrepeatedPage(definitions, values);
            return;
        }
        EnsureCapacity(_cells + definitions.Length);
        for (int i = 0; i < definitions.Length; i++) {
            if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
            int repetition = repetitions[i];
            if (repetition == 0) {
                if (_row >= _rows) throw Wire.Invalid("Column contains too many rows.");
                if (_starts != null) _starts[_row] = _cells;
                _row++;
            } else if (_row == 0) {
                throw Wire.Invalid("A column does not begin at a row boundary.");
            }
            if (_repetitions != null) _repetitions[_cells] = repetition;
            if (_definitions != null) {
                int definition = definitions[i];
                _definitions[_cells] = definition;
                _valueIndex![_cells] = definition == _maxDefinition ? _present++ : -1;
            } else {
                _present++;
            }
            _cells++;
        }
        if (values.Count > 0) _pages.Add(values);
    }

    // Without repetition every level is zero, so every cell starts a row.
    private void AddUnrepeatedPage(int[] definitions, PhysicalValues values) {
        if (definitions.Length > _rows - _row) throw Wire.Invalid("Column contains too many rows.");
        if (_definitions != null) {
            Array.Copy(definitions, 0, _definitions, _cells, definitions.Length);
            int[] valueIndex = _valueIndex!;
            for (int i = 0; i < definitions.Length; i++)
                valueIndex[_cells + i] = definitions[i] == _maxDefinition ? _present++ : -1;
        } else {
            _present += definitions.Length;
        }
        _cells += definitions.Length;
        _row += definitions.Length;
        if (values.Count > 0) _pages.Add(values);
    }

    private void EnsureCapacity(int cells) {
        if (_definitions != null && _definitions.Length < cells) {
            int size = Math.Max(cells, _definitions.Length * 2);
            Array.Resize(ref _definitions, size);
            Array.Resize(ref _valueIndex, size);
        }
        if (_repetitions != null && _repetitions.Length < cells) Array.Resize(ref _repetitions, Math.Max(cells, _repetitions.Length * 2));
    }

    internal void Finish() {
        if (_row != _rows) throw Wire.Invalid("Column row count differs from row-group metadata.");
        if (_starts != null) _starts[_row] = _cells;
        Values = _pages.Count == 0 ? PhysicalValues.Create(_physical, 0) : PhysicalValues.Concat(_pages, _physical);
        _pages.Clear();
    }

    internal int Definition(int cell) => _definitions?[cell] ?? 0;
    internal int Repetition(int cell) => _repetitions?[cell] ?? 0;

    /// <summary>Returns the value's index in <see cref="Values"/>, or -1 when the cell holds no value.</summary>
    internal int ValueIndex(int cell) => _valueIndex?[cell] ?? cell;

    internal object? Value(int cell) {
        int index = ValueIndex(cell);
        return index < 0 ? null : Values.Box(index);
    }

    internal CellSlice Row(int row) => _starts == null ? new(this, row, row + 1) : new(this, _starts[row], _starts[row + 1]);

    /// <summary>Decodes UTF-8 text, once per dictionary entry when the chunk is dictionary-encoded.</summary>
    internal string Text(int index) {
        if (Values is not DictionaryValues dictionary) return Wire.Utf8.GetString(Values.Bytes(index));
        int entry = dictionary.Indices[index];
        _dictionaryText ??= new string?[dictionary.Dictionary.Count];
        return _dictionaryText[entry] ??= Wire.Utf8.GetString(dictionary.Dictionary.Bytes(entry));
    }
}

internal readonly struct CellSlice {
    internal readonly ColumnRows Column;
    internal readonly int Start;
    internal readonly int End;
    internal CellSlice(ColumnRows column, int start, int end) {
        Column = column;
        Start = start;
        End = end;
    }
}

internal static class ColumnPages {
    // Decoded values stay typed: each page's values and their joined copy, plus a definition level and value index
    // per entry for optional columns and a repetition level for repeated ones. A byte array also costs a reference
    // and an array header; its content is covered by the page's uncompressed size.
    private static long ValueCost(SchemaNode leaf) =>
        (leaf.Definition > 0 ? 8 : 0) + (leaf.Repetition > 0 ? 4 : 0) + 2L * (leaf.Field.Physical switch { 0 => 1, 1 or 4 => 4, 2 or 5 => 8, _ => 32 });

    internal static ColumnRows Read(Stream input, ColumnChunk chunk, SchemaNode leaf, int rows, ParquetReadOptions options,
        DecodeBudget total, DecodeBudget group, CancellationToken token) {
        group.Charge((rows + 1L) * sizeof(int));
        var result = new ColumnRows(leaf, rows);
        input.Position = chunk.Offset;
        long remaining = chunk.Count;
        PhysicalValues? dictionary = null;
        bool sawData = false;
        while (remaining > 0) {
            token.ThrowIfCancellationRequested();
            using var window = new HeaderWindow(input, Math.Min(chunk.End - input.Position, 64 * 1024), token);
            var page = Compact.Read(window, 64 * 1024, 4096);
            group.Charge(window.Position);
            int kind = page.Int(1);
            int unpacked = Wire.Count((ulong)page.Integer(2), options.MaxPageBytes);
            int stored = Wire.Count((ulong)page.Integer(3), options.MaxPageBytes);
            if (stored > chunk.End - input.Position) throw Wire.Invalid("Page payload exceeds the column chunk.");
            if (kind == 1) {
                input.Position += stored;
                continue;
            }

            total.Charge(unpacked);
            group.Charge(unpacked);
            byte[] data = Wire.Bytes(input, stored, token);
            if (page.Has(4)) VerifyChecksum(data, page.Int(4), token);
            if (kind == 2) {
                if (dictionary != null || sawData) throw Wire.Invalid("Dictionary page is not first in its column chunk.");
                var header = page.Structure(7);
                int count = Wire.Count((ulong)header.Integer(1), int.MaxValue);
                if (header.Int(2) is not (0 or 2)) throw Wire.Invalid("Unsupported dictionary page encoding.");
                group.Charge(count * 40L);
                using var content = Wire.View(PageCompression.Decode(data, chunk.Codec, unpacked, token));
                dictionary = Encodings.ReadValues(content, leaf.Field, 0, count, null, group, total, token);
                continue;
            }
            if (kind != 0 && kind != 3) throw new NotSupportedException($"Parquet page type {kind} is unsupported.");

            sawData = true;
            var details = page.Structure(kind == 0 ? 5 : 8);
            int valueCount = Wire.Count((ulong)details.Integer(1), (int)Math.Min(int.MaxValue, remaining));
            group.Charge(valueCount * ValueCost(leaf));
            if (kind == 0) {
                using var content = Wire.View(PageCompression.Decode(data, chunk.Codec, unpacked, token));
                var repetitions = Encodings.Levels(content, leaf.Repetition, valueCount, details.Int(4), null);
                var definitions = Encodings.Levels(content, leaf.Definition, valueCount, details.Int(3), null);
                Append(result, content, leaf, details.Int(2), repetitions, definitions, dictionary, group, total, token);
            } else {
                ReadV2(result, leaf, details, data, unpacked, chunk.Codec, valueCount, dictionary, group, total, token);
            }
            remaining -= valueCount;
        }
        result.Finish();
        return result;
    }

    private static void ReadV2(ColumnRows rows, SchemaNode leaf, Compact details, byte[] data, int unpacked,
        int codec, int count, PhysicalValues? dictionary, DecodeBudget budget, DecodeBudget total, CancellationToken token) {
        int repLength = Wire.Count((ulong)details.Integer(6), Math.Min(data.Length, unpacked));
        int defLength = Wire.Count((ulong)details.Integer(5), Math.Min(data.Length, unpacked) - repLength);
        int levelSize = repLength + defLength;
        using var levelStream = Wire.View(data, 0, levelSize);
        var repetitions = Encodings.Levels(levelStream, leaf.Repetition, count, 3, repLength);
        var definitions = Encodings.Levels(levelStream, leaf.Definition, count, 3, defLength);
        if ((count > 0 && repetitions[0] != 0) || details.Int(3) != repetitions.Count(level => level == 0)
            || details.Int(2) != definitions.Count(level => level != leaf.Definition))
            throw Wire.Invalid("Page v2 row or null count disagrees with its levels.");
        using var storedValues = Wire.View(data, levelSize, data.Length - levelSize);
        using var values = Wire.View(PageCompression.Decode(Wire.Bytes(storedValues, (int)storedValues.Length, token),
            details.Boolean(7, true) && data.Length != levelSize ? codec : 0, unpacked - levelSize, token));
        Append(rows, values, leaf, details.Int(4), repetitions, definitions, dictionary, budget, total, token);
    }

    private static void Append(ColumnRows rows, Stream data, SchemaNode leaf, int encoding, int[] repetitions,
        int[] definitions, PhysicalValues? dictionary, DecodeBudget budget, DecodeBudget total, CancellationToken token) {
        int present = 0;
        for (int i = 0; i < definitions.Length; i++) if (definitions[i] == leaf.Definition) present++;
        var values = Encodings.ReadValues(data, leaf.Field, encoding, present, dictionary, budget, total, token);
        rows.AddPage(repetitions, definitions, values, token);
    }

    private static void VerifyChecksum(byte[] data, int expected, CancellationToken token) {
        uint crc = OfficeIMO.Drawing.OfficePngCrc32.Begin();
        for (int offset = 0; offset < data.Length; offset += Math.Min(65536, data.Length - offset)) {
            token.ThrowIfCancellationRequested();
            crc = OfficeIMO.Drawing.OfficePngCrc32.Append(crc, data, offset, Math.Min(65536, data.Length - offset));
        }
        if (OfficeIMO.Drawing.OfficePngCrc32.Complete(crc) != unchecked((uint)expected))
            throw Wire.Invalid("Page checksum differs from its header.");
    }
}
