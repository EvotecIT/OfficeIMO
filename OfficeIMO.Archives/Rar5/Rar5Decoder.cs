namespace OfficeIMO.Archives.Rar5;

/// <summary>Decodes one bounded algorithm-version-0 RAR5 member, preserving the pre-filter bytes in its LZ history.</summary>
internal sealed class Rar5Decoder {
    internal const int TableWork = 4096;
    internal const int MaxDictionarySize = 64 * 1024 * 1024;
    private readonly Rar5PackedReader _reader;
    private readonly Rar5CodeTables _tables = new();
    private readonly Rar5DecodedOutput _output;
    private readonly ArchiveBlockBudget _budget;
    private readonly CancellationToken _token;
    private readonly byte[] _history;
    private readonly int[] _distances = new int[4];
    private int _cursor;
    private int _lastLength;

    internal Rar5Decoder(Func<byte[], int, int> readPacked, long packedLength, long size, int dictionarySize,
        ArchiveBlockBudget budget, Action<byte[], int> write, CancellationToken token) {
        _reader = new Rar5PackedReader(readPacked, packedLength, token);
        _output = new Rar5DecodedOutput(size, budget, write, token);
        _budget = budget;
        _token = token;
        _history = new byte[(int)Math.Min(dictionarySize, size)];
    }

    internal void Decode() {
        bool first = true;
        do {
            _reader.StartBlock();
            if (first && !_reader.HasTables)
                throw new InvalidDataException("The first RAR5 compressed block has no Huffman tables.");
            if (!first) _budget.Charge(0, _reader.HasTables ? TableWork : 64);
            first = false;
            if (_reader.HasTables) _tables.Read(_reader);
            DecodeBlock();
        } while (!_reader.IsFinal);

        if (_reader.HasPackedBytes)
            throw new InvalidDataException("The RAR5 compressed member has trailing bytes after its final block.");
        _output.Finish();
    }

    private void DecodeBlock() {
        int tokensUntilCheck = 0;
        while (_reader.RemainingBits != 0) {
            if (tokensUntilCheck-- == 0) {
                _token.ThrowIfCancellationRequested();
                tokensUntilCheck = 4095;
            }
            int symbol = _tables.Main.Read(_reader);
            if (symbol < 256) {
                AppendLiteral((byte)symbol);
            } else if (symbol == 256) {
                _output.ReadFilter(_reader);
            } else {
                ReadMatch(symbol);
            }
        }
    }

    private void ReadMatch(int symbol) {
        if (symbol == 257) {
            if (_lastLength == 0) throw new InvalidDataException("A RAR5 repeat refers to an uninitialized match.");
        } else if (symbol < 262) {
            int recentIndex = symbol - 258;
            if (_distances[recentIndex] == 0)
                throw new InvalidDataException("A RAR5 repeat refers to an uninitialized distance.");
            RememberDistance(_distances[recentIndex], recentIndex);
            _lastLength = ReadLength(_tables.RepeatLength.Read(_reader));
        } else {
            int length = ReadLength(symbol - 262);
            int distance = ReadDistance();
            if (distance > 256) length++;
            if (distance > 8192) length++;
            if (distance > 262144) length++;
            RememberDistance(distance, _distances.Length - 1);
            _lastLength = length;
        }
        AppendMatch(_distances[0], _lastLength);
    }

    private void RememberDistance(int distance, int maxIndex) {
        for (int i = maxIndex; i > 0; i--) _distances[i] = _distances[i - 1];
        _distances[0] = distance;
    }

    private int ReadLength(int category) {
        if (category < 8) return category + 2;
        int suffixWidth = (category / 4) - 1;
        return 2 + ((4 + (category & 3)) << suffixWidth) + _reader.ReadBits(suffixWidth);
    }

    private int ReadDistance() {
        int category = _tables.Distance.Read(_reader);
        if (category < 4) return category + 1;
        if (category > 51) throw new InvalidDataException("A RAR5 match distance exceeds the supported dictionary.");
        int suffixWidth = (category - 2) / 2;
        int suffix = suffixWidth < 4 ? _reader.ReadBits(suffixWidth)
            : (_reader.ReadBits(suffixWidth - 4) << 4) | _tables.LowDistance.Read(_reader);
        return 1 + ((2 + (category & 1)) << suffixWidth) + suffix;
    }

    private void AppendLiteral(byte value) {
        _output.RequireSpace(1);
        _history[_cursor++] = value;
        if (_cursor == _history.Length) _cursor = 0;
        _output.Append(value);
    }

    private void AppendMatch(int distance, int length) {
        if (distance > _history.Length || distance > _output.Produced)
            throw new InvalidDataException("A RAR5 match distance exceeds its dictionary or available history.");
        _output.RequireSpace(length);
        int source = _cursor - distance;
        if (source < 0) source += _history.Length;
        while (length > 0) {
            int count = Math.Min(length, _history.Length - _cursor);
            if (distance == 1) {
                FillRepeated(count, _history[source]);
            } else if (distance >= count && count <= _history.Length - source) {
                Buffer.BlockCopy(_history, source, _history, _cursor, count);
            } else {
                CopyOverlapping(source, _cursor, count);
            }

            _output.Append(_history, _cursor, count);
            source += count;
            if (source >= _history.Length) source -= _history.Length;
            _cursor += count;
            if (_cursor == _history.Length) _cursor = 0;
            length -= count;
        }
    }

    private void FillRepeated(int count, byte value) {
        int filled = Math.Min(count, 16);
        for (int i = 0; i < filled; i++) _history[_cursor + i] = value;
        while (filled < count) {
            int take = Math.Min(filled, count - filled);
            Buffer.BlockCopy(_history, _cursor, _history, _cursor + filled, take);
            filled += take;
        }
    }

    private void CopyOverlapping(int source, int target, int count) {
        int end = target + count;
        while (target < end) {
            _history[target++] = _history[source++];
            if (source == _history.Length) source = 0;
        }
    }
}
