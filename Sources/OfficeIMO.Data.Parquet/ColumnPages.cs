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

internal sealed class ColumnRows {
    private readonly List<Cell> _cells;
    private readonly int[] _starts;
    private int _row;

    // A flat column holds exactly one cell per row, so sizing for the row count avoids regrowing the list.
    internal ColumnRows(int rowCount) {
        _starts = new int[rowCount + 1];
        _cells = new List<Cell>(rowCount);
    }

    internal void Add(Cell cell) {
        if (cell.Repetition == 0) {
            if (_row >= _starts.Length - 1) throw Wire.Invalid("Column contains too many rows.");
            _starts[_row++] = _cells.Count;
        } else if (_row == 0) {
            throw Wire.Invalid("A column does not begin at a row boundary.");
        }
        _cells.Add(cell);
    }

    internal void Finish() {
        if (_row != _starts.Length - 1) throw Wire.Invalid("Column row count differs from row-group metadata.");
        _starts[_row] = _cells.Count;
    }

    internal CellSlice Row(int row) => new(_cells, _starts[row], _starts[row + 1]);
}

internal readonly struct CellSlice {
    internal readonly List<Cell> Cells;
    internal readonly int Start;
    internal readonly int End;
    internal CellSlice(List<Cell> cells, int start, int end) {
        Cells = cells;
        Start = start;
        End = end;
    }
}

internal static class ColumnPages {
    internal static ColumnRows Read(Stream input, ColumnChunk chunk, SchemaNode leaf, int rows, ParquetReadOptions options,
        DecodeBudget total, DecodeBudget group, CancellationToken token) {
        group.Charge((rows + 1L) * sizeof(int));
        var result = new ColumnRows(rows);
        input.Position = chunk.Offset;
        long remaining = chunk.Count;
        object[]? dictionary = null;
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
                using var content = new MemoryStream(PageCompression.Decode(data, chunk.Codec, unpacked, token), false);
                dictionary = Encodings.ReadValues(content, leaf.Field, 0, count, null, group, total, token);
                continue;
            }
            if (kind != 0 && kind != 3) throw new NotSupportedException($"Parquet page type {kind} is unsupported.");

            sawData = true;
            var details = page.Structure(kind == 0 ? 5 : 8);
            int valueCount = Wire.Count((ulong)details.Integer(1), (int)Math.Min(int.MaxValue, remaining));
            group.Charge(valueCount * 80L);
            if (kind == 0) {
                using var content = new MemoryStream(PageCompression.Decode(data, chunk.Codec, unpacked, token), false);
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
        int codec, int count, object[]? dictionary, DecodeBudget budget, DecodeBudget total, CancellationToken token) {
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
        using var values = new MemoryStream(PageCompression.Decode(Wire.Bytes(storedValues, (int)storedValues.Length, token),
            details.Boolean(7, true) && data.Length != levelSize ? codec : 0, unpacked - levelSize, token), false);
        Append(rows, values, leaf, details.Int(4), repetitions, definitions, dictionary, budget, total, token);
    }

    private static void Append(ColumnRows rows, Stream data, SchemaNode leaf, int encoding, int[] repetitions,
        int[] definitions, object[]? dictionary, DecodeBudget budget, DecodeBudget total, CancellationToken token) {
        int present = definitions.Count(value => value == leaf.Definition);
        var values = Encodings.ReadValues(data, leaf.Field, encoding, present, dictionary, budget, total, token);
        int next = 0;
        for (int i = 0; i < definitions.Length; i++) {
            if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
            rows.Add(new Cell(repetitions[i], definitions[i], definitions[i] == leaf.Definition ? values[next++] : null));
        }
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
