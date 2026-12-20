namespace OfficeIMO.Archives.Rar5;

/// <summary>Decodes one bounded algorithm-version-0 RAR5 member, preserving the pre-filter bytes in its LZ history.</summary>
internal sealed class Rar5Decoder {
    internal const int TableWork = 4096;
    internal const int MaxDictionarySize = 1024 * 1024 * 1024;
    private readonly Rar5PackedReader _reader;
    private readonly SolidState _state;
    private readonly Rar5DecodedOutput _output;
    private readonly ArchiveBlockBudget _budget;
    private readonly CancellationToken _token;
    private readonly int _packedPaddingLimit;
    private int _cursor;
    private int _lastLength;

    internal Rar5Decoder(Func<byte[], int, int> readPacked, long packedLength, long size, int dictionarySize,
        ArchiveBlockBudget budget, Action<byte[], int> write, CancellationToken token, SolidState? solidState = null,
        bool blockAlignedCiphertext = false) {
        _reader = new Rar5PackedReader(readPacked, packedLength, token);
        _output = new Rar5DecodedOutput(size, budget, write, token);
        _budget = budget;
        _token = token;
        _packedPaddingLimit = blockAlignedCiphertext ? Rar5CbcReadStream.BlockSize - 1 : 0;
        _state = solidState ?? new SolidState((int)Math.Min(dictionarySize, size));
        _cursor = _state.Cursor;
        _lastLength = _state.LastLength;
    }

    internal void Decode() {
        bool first = true;
        bool hasTables = _state.HasTables;
        do {
            _reader.StartBlock();
            if (!_reader.HasTables && !hasTables)
                throw ArchiveCorruption.Create("The first RAR5 compressed block has no Huffman tables.");
            if (!first) _budget.Charge(0, _reader.HasTables ? TableWork : 64);
            first = false;
            if (_reader.HasTables) {
                _state.Tables.Read(_reader);
                hasTables = true;
            }
            DecodeBlock();
        } while (!_reader.IsFinal);

        if (_reader.PackedBytesRemaining > _packedPaddingLimit)
            throw ArchiveCorruption.Create("The RAR5 compressed member has trailing bytes after its final block.");
        _output.Finish();
        _state.HasTables = hasTables;
        _state.Cursor = _cursor;
        _state.LastLength = _lastLength;
        _state.ValidHistoryLength += (int)Math.Min(_output.Produced, _state.History.Length - _state.ValidHistoryLength);
    }

    private void DecodeBlock() {
        int tokensUntilCheck = 0;
        while (_reader.RemainingBits != 0) {
            if (tokensUntilCheck-- == 0) {
                _token.ThrowIfCancellationRequested();
                tokensUntilCheck = 4095;
            }
            int symbol = _state.Tables.Main.Read(_reader);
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
        int[] distances = _state.Distances;
        if (symbol == 257) {
            if (_lastLength == 0) throw ArchiveCorruption.Create("A RAR5 repeat refers to an uninitialized match.");
        } else if (symbol < 262) {
            int recentIndex = symbol - 258;
            if (distances[recentIndex] == 0)
                throw ArchiveCorruption.Create("A RAR5 repeat refers to an uninitialized distance.");
            RememberDistance(distances, distances[recentIndex], recentIndex);
            _lastLength = ReadLength(_state.Tables.RepeatLength.Read(_reader));
        } else {
            int length = ReadLength(symbol - 262);
            int distance = ReadDistance();
            if (distance > 256) length++;
            if (distance > 8192) length++;
            if (distance > 262144) length++;
            RememberDistance(distances, distance, distances.Length - 1);
            _lastLength = length;
        }
        AppendMatch(distances[0], _lastLength);
    }

    private static void RememberDistance(int[] distances, int distance, int maxIndex) {
        for (int i = maxIndex; i > 0; i--) distances[i] = distances[i - 1];
        distances[0] = distance;
    }

    private int ReadLength(int category) {
        if (category < 8) return category + 2;
        int suffixWidth = (category / 4) - 1;
        return 2 + ((4 + (category & 3)) << suffixWidth) + _reader.ReadBits(suffixWidth);
    }

    private int ReadDistance() {
        int category = _state.Tables.Distance.Read(_reader);
        if (category < 4) return category + 1;
        if (category > 59) throw ArchiveCorruption.Create("A RAR5 match distance exceeds the supported dictionary.");
        int suffixWidth = (category - 2) / 2;
        int suffix = suffixWidth < 4 ? _reader.ReadBits(suffixWidth)
            : (_reader.ReadBits(suffixWidth - 4) << 4) | _state.Tables.LowDistance.Read(_reader);
        return 1 + ((2 + (category & 1)) << suffixWidth) + suffix;
    }

    private void AppendLiteral(byte value) {
        _output.RequireSpace(1);
        byte[] history = _state.Reserve(_cursor, 1);
        history[_cursor++] = value;
        if (_cursor == history.Length && !_state.CanGrow) _cursor = 0;
        _output.Append(value);
    }

    private void AppendMatch(int distance, int length) {
        byte[] history = _state.Reserve(_cursor, length);
        if (distance > history.Length || distance - _state.ValidHistoryLength > _output.Produced)
            throw ArchiveCorruption.Create("A RAR5 match distance exceeds its dictionary or available history.");
        _output.RequireSpace(length);
        int source = _cursor - distance;
        if (source < 0) source += history.Length;
        while (length > 0) {
            int count = Math.Min(length, history.Length - _cursor);
            if (distance == 1) {
                FillRepeated(history, _cursor, count, history[source]);
            } else if (distance >= count && count <= history.Length - source) {
                Buffer.BlockCopy(history, source, history, _cursor, count);
            } else {
                CopyOverlapping(history, source, _cursor, count);
            }

            _output.Append(history, _cursor, count);
            source += count;
            if (source >= history.Length) source -= history.Length;
            _cursor += count;
            if (_cursor == history.Length && !_state.CanGrow) _cursor = 0;
            length -= count;
        }
    }

    private static void FillRepeated(byte[] history, int target, int count, byte value) {
        int filled = Math.Min(count, 16);
        for (int i = 0; i < filled; i++) history[target + i] = value;
        while (filled < count) {
            int take = Math.Min(filled, count - filled);
            Buffer.BlockCopy(history, target, history, target + filled, take);
            filled += take;
        }
    }

    private static void CopyOverlapping(byte[] history, int source, int target, int count) {
        int end = target + count;
        while (target < end) {
            history[target++] = history[source++];
            if (source == history.Length) source = 0;
        }
    }

    /// <summary>Raw LZ history and coding state shared by one solid group. Discard it after any failed member read.</summary>
    internal sealed class SolidState {
        internal SolidState(int historyCapacity) {
            if (historyCapacity < 0 || historyCapacity > MaxDictionarySize)
                throw new ArgumentOutOfRangeException(nameof(historyCapacity));
            _capacity = historyCapacity;
            History = new byte[Math.Min(historyCapacity, 128 * 1024)];
        }

        private readonly int _capacity;
        internal byte[] History { get; private set; }

        // Grow before the first wrap, while history is still in chronological order.
        internal byte[] Reserve(int cursor, int count) {
            if (History.Length < _capacity && count > History.Length - cursor) {
                int next = Math.Min(_capacity, History.Length * 2);
                var expanded = new byte[next];
                Buffer.BlockCopy(History, 0, expanded, 0, cursor);
                History = expanded;
            }
            return History;
        }

        internal bool CanGrow => History.Length < _capacity;
        internal Rar5CodeTables Tables { get; } = new();
        internal int[] Distances { get; } = new int[4];
        internal int Cursor { get; set; }
        internal int ValidHistoryLength { get; set; }
        internal int LastLength { get; set; }
        internal bool HasTables { get; set; }
    }
}
