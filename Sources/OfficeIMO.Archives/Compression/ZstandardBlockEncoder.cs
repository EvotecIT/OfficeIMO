namespace OfficeIMO.Archives.Compression;

/// <summary>Encodes Zstandard compressed blocks with a frame-local match history.</summary>
internal sealed partial class ZstandardBlockEncoder {
    internal const int MaximumBlockCapacity = 128 * 1024;
    private static readonly SequenceStates LiteralStates = new(ZstandardSequenceTables.DefaultLiteralLengths);
    private static readonly SequenceStates MatchStates = new(ZstandardSequenceTables.DefaultMatchLengths);
    private static readonly SequenceStates OffsetStates = new(ZstandardSequenceTables.DefaultOffsets);

    private Sequence[] _sequences = Array.Empty<Sequence>();
    private byte[] _literalCodes = Array.Empty<byte>();
    private byte[] _offsetCodes = Array.Empty<byte>();
    private byte[] _matchCodes = Array.Empty<byte>();
    private byte[] _literals = Array.Empty<byte>();
    private byte[] _payload = Array.Empty<byte>();
    private readonly int _window;
    private readonly bool _pooled;
    private readonly int _levelLongBits;
    private readonly int _levelShortBits;
    private readonly int _levelChainBits;
    private RepeatOffsets _repeats;
    // How often each code occurs in the current block, counted while the codes are assigned.
    private readonly int[] _literalLengthCounts = new int[LiteralAlphabet];
    private readonly int[] _matchLengthCounts = new int[MatchAlphabet];
    private readonly int[] _offsetCounts = new int[OffsetAlphabet];
    private SequenceStates? _lastLiterals;
    private SequenceStates? _lastOffsets;
    private SequenceStates? _lastMatches;

    /// <param name="window">The frame's window size, a power of two. A level without chains looks back 2 MiB at most.</param>
    /// <param name="blockSize">The largest block the caller passes, which also bounds the tables when the whole input is one block.</param>
    /// <param name="level">The compression level.</param>
    /// <param name="dictionary">Content, repeat offsets and tables the frame starts from, or null.</param>
    /// <param name="pooled">Whether the buffers come from the shared pools, which <see cref="Release"/> gives them back to.</param>
    internal ZstandardBlockEncoder(int window, int blockSize, ArchiveCompressionLevel level,
        ZstandardDictionaryData? dictionary = null, bool pooled = false) {
        _pooled = pooled;
        (_search, _levelLongBits, _levelShortBits, _levelChainBits, _skipShift, _depth, _nice) = level switch {
            ArchiveCompressionLevel.Fastest => (Search.Single, 0, 16, 0, 5, 0, 0),
            ArchiveCompressionLevel.Fast => (Search.Double, 17, 16, 0, 6, 0, 0),
            ArchiveCompressionLevel.Best => (Search.Chain, 0, 18, 20, 0, 24, 128),
            ArchiveCompressionLevel.Smallest => (Search.Chain, 0, 20, 22, 0, 96, int.MaxValue),
            _ => (Search.Double, 18, 14, 0, 5, 0, 0)
        };
        _defaultSearch = level == ArchiveCompressionLevel.Default;
        _window = _search == Search.Chain ? window : Math.Min(window, TaggedWindow);
        int prefix = dictionary == null ? 0 : Math.Min(dictionary.Content.Length, _window);
        Restart(blockSize, prefix);
        if (dictionary != null) StartFromDictionary(dictionary, prefix);
    }

    /// <summary>Starts a new frame without a dictionary whose blocks are at most <paramref name="blockSize"/> bytes. Its
    /// output is the same as a new encoder's: the block size decides how much of each table is used, and the arrays only
    /// grow.</summary>
    internal void Restart(int blockSize) => Restart(blockSize, prefix: 0);

    private void Restart(int blockSize, int prefix) {
        // A frame that is one small block needs no more table entries than it has positions, dictionary included.
        int sizeBits = Log2((uint)Math.Max(blockSize + prefix, 1024) - 1) + 2;
        // A final short block alone has fewer distinct positions than the full long table.
        if (_defaultSearch && blockSize < MaximumBlockCapacity && prefix == 0) sizeBits--;
        _longBits = Math.Min(_levelLongBits, sizeBits);
        _shortBits = Math.Min(_levelShortBits, sizeBits);
        int chain = _levelChainBits > 0 ? 1 << Math.Min(_levelChainBits, sizeBits) : 0;
        if (_longBits > 0) Clear(ref _long, 1 << _longBits);
        Clear(ref _short, 1 << _shortBits);
        Clear(ref _chain, chain);
        _chainMask = chain - 1;
        _blockSize = blockSize;
        _capacity = 2 * _window + blockSize + Slack;
        _end = 0;
        ExpectedInput = 0;
        _base = 1;
        _repeats = new RepeatOffsets(1, 4, 8);
        _lastTree = null;
        _lastLiterals = _lastOffsets = _lastMatches = null;
        if (_source.Length < prefix + blockSize + Slack) GrowHistory(prefix + blockSize + Slack);
        int sequenceCapacity = blockSize / MinimumMatch + 1;
        Grow(ref _sequences, sequenceCapacity);
        Grow(ref _literalCodes, sequenceCapacity);
        Grow(ref _offsetCodes, sequenceCapacity);
        Grow(ref _matchCodes, sequenceCapacity);
        Grow(ref _literals, blockSize + 16);
        Grow(ref _payload, blockSize + 512);
    }

    private void Clear(ref int[] table, int length) {
        if (table.Length < length && !_pooled) {
            table = new int[length];
            return;
        }
        Grow(ref table, length);
        Array.Clear(table, 0, length);
    }

    /// <summary>Replaces a buffer that is too short with a longer one, whose content is undefined.</summary>
    private void Grow<T>(ref T[] buffer, int length) {
        // Pools round every length up differently, so one buffer that is long enough says nothing about the others.
        if (buffer.Length >= length) return;
        Return(ref buffer);
        buffer = _pooled ? System.Buffers.ArrayPool<T>.Shared.Rent(length) : ArchiveBuffers.Allocate<T>(length);
    }

    /// <summary>Gives a pooled buffer back, cleared because every one but the tables holds some of the content.</summary>
    private void Return<T>(ref T[] buffer) {
        T[] returned = buffer;
        buffer = Array.Empty<T>();
        if (_pooled && returned.Length > 0) System.Buffers.ArrayPool<T>.Shared.Return(returned, clearArray: typeof(T) != typeof(int));
    }

    /// <summary>Gives every pooled buffer back. The encoder can't be used after that.</summary>
    internal void Release() {
        ReleaseHistory();
        Return(ref _long);
        Return(ref _short);
        Return(ref _chain);
        Return(ref _sequences);
        Return(ref _literalCodes);
        Return(ref _offsetCodes);
        Return(ref _matchCodes);
        Return(ref _literals);
        Return(ref _payload);
    }

    /// <summary>Places the end of the dictionary content before the first block, as the decoder does, and indexes it so
    /// matches can reach it, then takes the dictionary's repeat offsets and, when it has them, its tables as the ones a
    /// block can repeat.</summary>
    private void StartFromDictionary(ZstandardDictionaryData dictionary, int prefix) {
        byte[] content = dictionary.Content;
        Buffer.BlockCopy(content, content.Length - prefix, _source, 0, prefix);
        _end = prefix;
        IndexHistory(prefix);
        _dictionary = dictionary;
        _indexed = (Copy(_long), Copy(_short), Copy(_chain));
        int[] repeats = dictionary.Repeats;
        _repeats = new RepeatOffsets(repeats[0], repeats[1], repeats[2]);
        if (dictionary.Huffman is { } huffman) _lastTree = LiteralTreeFrom(huffman);
        if (dictionary.LiteralLengths is { } literals) _lastLiterals = new SequenceStates(literals);
        if (dictionary.Offsets is { } offsets) _lastOffsets = new SequenceStates(offsets);
        if (dictionary.MatchLengths is { } matches) _lastMatches = new SequenceStates(matches);
    }

    internal byte[] Payload => _payload;

    /// <summary>Starts a run of blocks that depends on nothing before it in the frame: no history, no tables to repeat,
    /// and no repeat offsets until this run's own matches set them, because the decoder's come from blocks this encoder
    /// didn't see.</summary>
    internal void StartIndependentPart() {
        Array.Clear(_long, 0, _long.Length);
        Array.Clear(_short, 0, _short.Length);
        Array.Clear(_chain, 0, _chain.Length);
        _end = 0;
        _base = 1;
        // No match distance reaches int.MaxValue, so these never match and are never coded as repeats.
        _repeats = new RepeatOffsets(int.MaxValue, int.MaxValue, int.MaxValue);
        _lastTree = null;
        _lastLiterals = _lastOffsets = _lastMatches = null;
    }

    /// <summary>
    /// Indexes the <paramref name="length"/> bytes the caller placed in <see cref="Input"/> and returns their compressed
    /// size, or zero when raw or RLE uses fewer bytes. The bytes stay where they are, so the caller can store them raw.
    /// </summary>
    internal int Encode(int length, bool uniform) {
        if (length == 0) return 0;
        int start = _end;
        _end += length;
        _historyUsed = Math.Max(_historyUsed, _end);
        if (uniform) return 0;

        RepeatOffsets repeats = _repeats;
        int count = FindSequences(start, start + length, repeats.First, out int literals);
        CodeSequences(count, ref repeats);
        Statistics?.Add(this, count, literals);
        int cursor = WriteLiterals(literals, out LiteralTree? tree);
        if (cursor >= length) return 0;
        if (count < 128) {
            _payload[cursor++] = (byte)count;
        } else if (count < 0x7f00) {
            _payload[cursor++] = (byte)(128 + (count >> 8));
            _payload[cursor++] = (byte)count;
        } else {
            _payload[cursor++] = 255;
            _payload[cursor++] = (byte)(count - 0x7f00);
            _payload[cursor++] = (byte)((count - 0x7f00) >> 8);
        }
        if (count == 0) {
            if (cursor >= length) return 0;
            _lastTree = tree;
            return cursor;
        }

        TableEncoding literalsTable = ChooseTable(_literalLengthCounts, count, 9, LiteralStates, _lastLiterals);
        TableEncoding offsetsTable = ChooseTable(_offsetCounts, count, 8, OffsetStates, _lastOffsets);
        TableEncoding matchesTable = ChooseTable(_matchLengthCounts, count, 9, MatchStates, _lastMatches);
        _payload[cursor++] = (byte)(literalsTable.Mode << 6 | offsetsTable.Mode << 4 | matchesTable.Mode << 2);
        cursor = WriteTableHeader(literalsTable, cursor);
        cursor = WriteTableHeader(offsetsTable, cursor);
        cursor = WriteTableHeader(matchesTable, cursor);
        if (cursor >= length) return 0;

        int encoded = WriteSequences(count, literalsTable.States, offsetsTable.States, matchesTable.States, cursor);
        if (encoded >= length) return 0;
        _lastTree = tree;
        _lastLiterals = literalsTable.States;
        _lastOffsets = offsetsTable.States;
        _lastMatches = matchesTable.States;
        _repeats = repeats;
        return encoded;
    }

    private int WriteTableHeader(TableEncoding table, int cursor) {
        // Table headers are short; the payload's spare space holds them before the caller compares sizes.
        if (cursor + table.Header.Length > _payload.Length) return _payload.Length;
        Buffer.BlockCopy(table.Header, 0, _payload, cursor, table.Header.Length);
        return cursor + table.Header.Length;
    }

    private static readonly byte[] SmallLiteralCodes = SmallCodes(ZstandardSequenceTables.LiteralLengthBaselines, 64, 0);
    private static readonly byte[] SmallMatchCodes = SmallCodes(ZstandardSequenceTables.MatchLengthBaselines, 128, 3);

    private static byte LiteralLengthCode(int length) =>
        length < SmallLiteralCodes.Length ? SmallLiteralCodes[length] : (byte)(Log2((uint)length) + 19);

    private static byte MatchLengthCode(int length) {
        int value = length - 3;
        return value < SmallMatchCodes.Length ? SmallMatchCodes[value] : (byte)(Log2((uint)value) + 36);
    }

    private static byte[] SmallCodes(int[] baselines, int count, int bias) {
        var codes = new byte[count];
        for (int value = 0; value < count; value++) {
            int index = Array.BinarySearch(baselines, value + bias);
            codes[value] = (byte)(index >= 0 ? index : ~index - 1);
        }
        return codes;
    }

    private static int Log2(uint value) {
#if NET8_0_OR_GREATER
        return System.Numerics.BitOperations.Log2(value);
#else
        int bit = 0;
        while ((value >>= 1) != 0) bit++;
        return bit;
#endif
    }

    /// <summary>A run of literals and the match after it; the finder stores the match distance, coding its offset value.</summary>
    private struct Sequence {
        internal Sequence(int literals, int length, int offset) {
            Literals = literals;
            Length = length;
            Offset = offset;
        }

        internal int Literals { get; }
        internal int Length { get; }
        internal int Offset { get; set; }
    }

    /// <summary>
    /// Encodes with an FSE decode table by running it backwards: for each symbol, its states in the order of the
    /// successor ranges they cover, so the state that leads to a given successor is one index computation away.
    /// </summary>
    private sealed class SequenceStates {
        private readonly ZstandardFseTable _decode;
        private readonly int _size;
        private readonly int[] _count;
        // Per symbol: where its states start minus its state count, and what to add to a successor value so that the
        // upper half of the sum is the number of bits its state reads.
        private readonly SymbolTransform[] _symbols;
        private readonly ushort[] _states;
        // Per state: the baseline of the successors it covers, and its bit count in the upper half.
        private readonly int[] _transitions;

        internal readonly struct SymbolTransform {
            /// <param name="offset">Where the symbol's states start, minus how many it has.</param>
            /// <param name="threshold">The successor value below which a state reads one bit fewer.</param>
            /// <param name="bits">The larger bit count.</param>
            internal SymbolTransform(int offset, int threshold, int bits) {
                Offset = offset;
                _bias = (bits << 16) - threshold;
            }

            private readonly int _bias;
            internal int Offset { get; }

            /// <summary>How many bits lead to a successor. Which of the two counts it is can't be predicted, so there is no
            /// branch. Values stay below 2^16.</summary>
            internal int Bits(int value) => (value + _bias) >> 16;
        }

        internal SequenceStates(ZstandardFseTable decode) {
            _decode = decode;
            byte[] symbols = decode.Symbols;
            _size = symbols.Length;
            int alphabet = 0;
            foreach (byte symbol in symbols) alphabet = Math.Max(alphabet, symbol + 1);
            _count = new int[alphabet];
            _symbols = new SymbolTransform[alphabet];
            _states = new ushort[_size];
            _transitions = new int[_size];
            foreach (byte symbol in symbols) _count[symbol]++;
            var first = new int[alphabet];
            for (int symbol = 0, offset = 0; symbol < alphabet; symbol++) {
                int count = _count[symbol];
                first[symbol] = offset;
                int bits = count <= 1 ? decode.AccuracyLog : decode.AccuracyLog - Log2((uint)(count - 1));
                _symbols[symbol] = new SymbolTransform(offset - count, count << bits, bits);
                offset += count;
            }
            for (int state = 0; state < _size; state++) {
                int symbol = symbols[state];
                // Each state of a symbol covers successors from its baseline, which encodes its rank among them.
                int rank = ((decode.Baselines[state] + _size) >> decode.Bits[state]) - _count[symbol];
                _states[first[symbol] + rank] = (ushort)state;
                _transitions[state] = decode.Baselines[state] | decode.Bits[state] << 16;
            }
        }

        internal int AccuracyLog => _decode.AccuracyLog;

        internal bool Represents(int symbol) => symbol < _count.Length && _count[symbol] != 0;

        internal int TerminalState(int symbol, bool needsBits) {
            for (int state = 0; state < _decode.Symbols.Length; state++) {
                if (_decode.Symbols[state] == symbol && (!needsBits || _decode.Bits[state] != 0)) return state;
            }
            throw new InvalidOperationException("The terminal symbol cannot be encoded with this FSE table.");
        }

        /// <summary>Fixed-point units per bit in <see cref="Cost"/>.</summary>
        internal const int CostUnit = 256;

        // CostUnit * log2(n) for every state count a table can give a symbol.
        private static readonly int[] Log2Units = BuildLog2Units(1 << 9);

        private static int[] BuildLog2Units(int size) {
            var units = new int[size + 1];
            for (int count = 1; count <= size; count++) units[count] = (int)Math.Round(CostUnit * Math.Log(count, 2));
            return units;
        }

        /// <summary>The estimated cost, in <see cref="CostUnit"/>s, of coding symbols with these counts; MaxValue when one isn't in the table.</summary>
        internal long Cost(ReadOnlySpan<int> frequencies) {
            long cost = (long)AccuracyLog * CostUnit;
            int log = AccuracyLog * CostUnit;
            for (int symbol = 0; symbol < frequencies.Length; symbol++) {
                int frequency = frequencies[symbol];
                if (frequency == 0) continue;
                if (symbol >= _count.Length || _count[symbol] == 0) return long.MaxValue;
                cost += (long)frequency * (log - Log2Units[_count[symbol]]);
            }
            return cost;
        }

        internal int PreviousState(int symbol, int next) {
            int value = next + _size;
            SymbolTransform transform = _symbols[symbol];
            return _states[transform.Offset + (value >> transform.Bits(value))];
        }

        internal int Transition(int state) => _transitions[state];

        internal int Size => _size;
        internal SymbolTransform[] Symbols => _symbols;
        internal ushort[] States => _states;

        internal int Precede(int symbol, int next, bool transition, ref SequenceBits bits) {
            int state = PreviousState(symbol, next);
            if (transition) {
                int packed = _transitions[state];
                bits.Add(next - (packed & 0xFFFF), packed >> 16);
            }
            return state;
        }
    }

    /// <summary>Writes little-endian bit groups in forward order, with the RFC end marker after the last group.</summary>
    private struct SequenceBits {
        private readonly byte[] _bytes;
        private int _cursor;
        private ulong _value;
        private int _length;

        internal SequenceBits(byte[] bytes, int cursor) {
            _bytes = bytes;
            _cursor = cursor;
            _value = 0;
            _length = 0;
        }

        /// <summary>Adds the low <paramref name="length"/> bits; callers pass values that fit, of at most 31 bits.</summary>
        internal void Add(int value, int length) {
            _value |= (ulong)(uint)value << _length;
            _length += length;
            if (_length >= 32) Spill();
        }

        internal int Flush() {
            while (_length > 0) {
                Emit((byte)_value);
                _value >>= 8;
                _length -= 8;
            }
            _length = 0;
            return _cursor;
        }

        internal int Finish() {
            Add(1, 1);
            return Flush();
        }

        private void Spill() {
            uint word = (uint)_value;
            if (_cursor <= _bytes.Length - sizeof(uint)) {
                System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(_bytes.AsSpan(_cursor, sizeof(uint)), word);
                _cursor += sizeof(uint);
            } else {
                for (int index = 0; index < sizeof(uint); index++) Emit((byte)(word >> (8 * index)));
            }
            _value >>= 32;
            _length -= 32;
        }

        private void Emit(byte value) {
            if (_cursor < _bytes.Length) _bytes[_cursor] = value;
            _cursor++;
        }
    }
}
