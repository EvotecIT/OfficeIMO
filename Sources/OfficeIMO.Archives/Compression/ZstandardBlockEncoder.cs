namespace OfficeIMO.Archives.Compression;

/// <summary>Encodes Zstandard compressed blocks with a frame-local match history.</summary>
internal sealed partial class ZstandardBlockEncoder {
    internal const int MaximumBlockCapacity = 128 * 1024;
    private static readonly SequenceStates LiteralStates = new(ZstandardSequenceTables.DefaultLiteralLengths);
    private static readonly SequenceStates MatchStates = new(ZstandardSequenceTables.DefaultMatchLengths);
    private static readonly SequenceStates OffsetStates = new(ZstandardSequenceTables.DefaultOffsets);

    private readonly Sequence[] _sequences;
    private readonly byte[] _literalCodes;
    private readonly byte[] _offsetCodes;
    private readonly byte[] _matchCodes;
    private readonly byte[] _literals;
    private readonly byte[] _payload;
    private readonly int _window;
    private readonly int _searchDepth;
    private readonly int _minimumMatch;
    private readonly int _insertStride;
    private readonly int[] _heads = new int[1 << HashBits];
    private int[] _previous;
    private byte[] _history;
    private int _end = 1;
    private RepeatOffsets _repeats = new(1, 4, 8);
    private SequenceStates? _lastLiterals;
    private SequenceStates? _lastOffsets;
    private SequenceStates? _lastMatches;

    internal ZstandardBlockEncoder(int window, int blockSize, ArchiveCompressionLevel level) {
        _window = window;
        (_searchDepth, _minimumMatch, _insertStride) = level switch {
            ArchiveCompressionLevel.Fastest => (1, 7, 4),
            ArchiveCompressionLevel.Fast => (4, 5, 2),
            ArchiveCompressionLevel.Best => (32, 4, 1),
            ArchiveCompressionLevel.Smallest => (96, 4, 1),
            _ => (12, 4, 1)
        };
        int sequenceCapacity = blockSize / _minimumMatch;
        _sequences = new Sequence[sequenceCapacity];
        _literalCodes = new byte[sequenceCapacity];
        _offsetCodes = new byte[sequenceCapacity];
        _matchCodes = new byte[sequenceCapacity];
        _literals = new byte[blockSize];
        _payload = new byte[blockSize + 512];
        _previous = new int[Math.Min(window, blockSize)];
        _history = new byte[2 * blockSize + 1];
    }

    internal byte[] Payload => _payload;

    /// <summary>Indexes the block and returns its compressed size, or zero when raw or RLE uses fewer bytes.</summary>
    internal int Encode(byte[] block, int length, bool uniform) {
        if (length == 0) return 0;
        int start = Append(block, length);
        if (uniform) {
            IndexUniform(start);
            return 0;
        }

        RepeatOffsets repeats = _repeats;
        int count = FindSequences(start, ref repeats, out int literals);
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

        TableEncoding literalsTable = ChooseTable(_literalCodes.AsSpan(0, count), LiteralAlphabet, 9, LiteralStates, _lastLiterals);
        TableEncoding offsetsTable = ChooseTable(_offsetCodes.AsSpan(0, count), OffsetAlphabet, 8, OffsetStates, _lastOffsets);
        TableEncoding matchesTable = ChooseTable(_matchCodes.AsSpan(0, count), MatchAlphabet, 9, MatchStates, _lastMatches);
        _payload[cursor++] = (byte)(literalsTable.Mode << 6 | offsetsTable.Mode << 4 | matchesTable.Mode << 2);
        foreach (TableEncoding table in new[] { literalsTable, offsetsTable, matchesTable }) {
            if (cursor + table.Header.Length >= length) return 0;
            Buffer.BlockCopy(table.Header, 0, _payload, cursor, table.Header.Length);
            cursor += table.Header.Length;
        }

        var bits = new SequenceBits(_payload, cursor);
        int literalState = 0;
        int offsetState = 0;
        int matchState = 0;
        for (int index = count - 1; index >= 0; index--) {
            Sequence sequence = _sequences[index];
            int literalCode = _literalCodes[index];
            int matchCode = _matchCodes[index];
            int offsetCode = _offsetCodes[index];
            // Reverse the reader's state transitions and then reverse its extra-bit order.
            bool transition = index != count - 1;
            offsetState = offsetsTable.States.Precede(offsetCode, offsetState, transition, ref bits);
            matchState = matchesTable.States.Precede(matchCode, matchState, transition, ref bits);
            literalState = literalsTable.States.Precede(literalCode, literalState, transition, ref bits);
            bits.Add(sequence.Literals - ZstandardSequenceTables.LiteralLengthBaselines[literalCode],
                ZstandardSequenceTables.LiteralLengthExtraBits[literalCode]);
            bits.Add(sequence.Length - ZstandardSequenceTables.MatchLengthBaselines[matchCode],
                ZstandardSequenceTables.MatchLengthExtraBits[matchCode]);
            bits.Add(sequence.OffsetValue - (1 << offsetCode), offsetCode);
        }
        bits.Add(matchState, matchesTable.States.AccuracyLog);
        bits.Add(offsetState, offsetsTable.States.AccuracyLog);
        bits.Add(literalState, literalsTable.States.AccuracyLog);
        int encoded = bits.Finish();
        if (encoded >= length) return 0;
        _lastTree = tree;
        _lastLiterals = literalsTable.States;
        _lastOffsets = offsetsTable.States;
        _lastMatches = matchesTable.States;
        _repeats = repeats;
        return encoded;
    }

    private static int Code(int[] baselines, int value) {
        int index = Array.BinarySearch(baselines, value);
        return index >= 0 ? index : ~index - 1;
    }

    private readonly struct Sequence {
        internal Sequence(int literals, int length, int offsetValue) {
            Literals = literals;
            Length = length;
            OffsetValue = offsetValue;
        }

        internal int Literals { get; }
        internal int Length { get; }
        internal int OffsetValue { get; }
    }

    /// <summary>Inverts the predefined FSE decode table by symbol and successor state.</summary>
    private sealed class SequenceStates {
        private readonly ZstandardFseTable _decode;
        private readonly ushort[,] _previous;
        private readonly bool[] _represented;

        internal SequenceStates(ZstandardFseTable decode) {
            _decode = decode;
            _previous = new ushort[decode.Symbols.Max() + 1, decode.Symbols.Length];
            _represented = new bool[_previous.GetLength(0)];
            for (int state = 0; state < decode.Symbols.Length; state++) {
                _represented[decode.Symbols[state]] = true;
                int start = decode.Baselines[state];
                int end = start + (1 << decode.Bits[state]);
                for (int next = start; next < end; next++) _previous[decode.Symbols[state], next] = (ushort)state;
            }
        }

        internal int AccuracyLog => _decode.AccuracyLog;

        internal bool Represents(int symbol) => symbol < _represented.Length && _represented[symbol];

        internal int TerminalState(int symbol, bool needsBits) {
            for (int state = 0; state < _decode.Symbols.Length; state++) {
                if (_decode.Symbols[state] == symbol && (!needsBits || _decode.Bits[state] != 0)) return state;
            }
            throw new InvalidOperationException("The terminal symbol cannot be encoded with this FSE table.");
        }

        internal int TransitionBits(int state) => _decode.Bits[state];

        internal int PreviousState(int symbol, int next) => _previous[symbol, next];

        internal int Precede(int symbol, int next, bool transition, ref SequenceBits bits) {
            int state = _previous[symbol, next];
            if (transition) bits.Add(next - _decode.Baselines[state], _decode.Bits[state]);
            return state;
        }
    }

    /// <summary>Writes little-endian bit groups in forward order, with the RFC end marker after the last group.</summary>
    private struct SequenceBits {
        private readonly byte[] _bytes;
        private int _cursor;
        private uint _value;
        private int _length;

        internal SequenceBits(byte[] bytes, int cursor) {
            _bytes = bytes;
            _cursor = cursor;
            _value = 0;
            _length = 0;
        }

        internal void Add(int value, int length) {
            _value |= (uint)value << _length;
            _length += length;
            while (_length >= 8) {
                Emit((byte)_value);
                _value >>= 8;
                _length -= 8;
            }
        }

        internal int Flush() {
            if (_length != 0) Emit((byte)_value);
            return _cursor;
        }

        internal int Finish() {
            Emit((byte)(_value | (1u << _length)));
            return _cursor;
        }

        private void Emit(byte value) {
            if (_cursor < _bytes.Length) _bytes[_cursor] = value;
            _cursor++;
        }
    }
}
