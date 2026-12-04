namespace OfficeIMO.Archives.Compression;

/// <summary>Encodes a block with raw literals and predefined sequence tables (RFC 8878, section 3.1.1.3).</summary>
/// <remarks>Greedy matches use a single prior position per hash and stay within the block. Match search, candidate
/// storage and sequence count are bounded independently of the stream length.</remarks>
internal sealed class ZstandardBlockEncoder {
    internal const int BlockCapacity = 64 * 1024;
    private const int HashBits = 14;
    internal const int MinimumMatch = 8;
    private const int LiteralHeaderSize = 3;
    private static readonly SequenceStates LiteralStates = new(ZstandardSequenceTables.DefaultLiteralLengths);
    private static readonly SequenceStates MatchStates = new(ZstandardSequenceTables.DefaultMatchLengths);
    private static readonly SequenceStates OffsetStates = new(ZstandardSequenceTables.DefaultOffsets);

    private readonly int[] _positions = new int[1 << HashBits];
    private readonly Sequence[] _sequences = new Sequence[BlockCapacity / MinimumMatch];
    // Leave room for the literal header before collecting literals. Encoding never writes past this buffer.
    private readonly byte[] _payload = new byte[BlockCapacity];

    internal byte[] Payload => _payload;

    /// <summary>Returns the encoded length, or zero if the block is better stored raw.</summary>
    internal int Encode(byte[] block, int length) {
        if (length <= MinimumMatch) return 0;
        int count = FindSequences(block, length, out int literals);
        if (count == 0) return 0;

        // A three-byte raw-literal header supports the whole block with no shifting of collected literals.
        int header = (literals << 4) | 12;
        _payload[0] = (byte)header;
        _payload[1] = (byte)(header >> 8);
        _payload[2] = (byte)(header >> 16);
        int cursor = LiteralHeaderSize + literals;
        if (count >= 128) _payload[cursor++] = (byte)(128 + (count >> 8));
        _payload[cursor++] = (byte)count;
        _payload[cursor++] = 0; // All three symbol tables use Predefined_Mode.

        var bits = new SequenceBits(_payload, cursor);
        int literalState = 0;
        int offsetState = 0;
        int matchState = 0;
        for (int index = count - 1; index >= 0; index--) {
            Sequence sequence = _sequences[index];
            int literalCode = Code(ZstandardSequenceTables.LiteralLengthBaselines, sequence.Literals);
            int matchCode = Code(ZstandardSequenceTables.MatchLengthBaselines, sequence.Length);
            int offsetCode = ZstandardDecoder.HighBit((uint)sequence.OffsetValue);
            // The decoder reads backwards. Each preceding sequence supplies the transition to its successor.
            bool transition = index != count - 1;
            offsetState = OffsetStates.Precede(offsetCode, offsetState, transition, ref bits);
            matchState = MatchStates.Precede(matchCode, matchState, transition, ref bits);
            literalState = LiteralStates.Precede(literalCode, literalState, transition, ref bits);
            bits.Add(sequence.Literals - ZstandardSequenceTables.LiteralLengthBaselines[literalCode],
                ZstandardSequenceTables.LiteralLengthExtraBits[literalCode]);
            bits.Add(sequence.Length - ZstandardSequenceTables.MatchLengthBaselines[matchCode],
                ZstandardSequenceTables.MatchLengthExtraBits[matchCode]);
            bits.Add(sequence.OffsetValue - (1 << offsetCode), offsetCode);
        }
        bits.Add(matchState, MatchStates.AccuracyLog);
        bits.Add(offsetState, OffsetStates.AccuracyLog);
        bits.Add(literalState, LiteralStates.AccuracyLog);
        int encoded = bits.Finish();
        return encoded < length ? encoded : 0;
    }

    private int FindSequences(byte[] block, int length, out int literals) {
        Array.Clear(_positions, 0, _positions.Length);
        int anchor = 0;
        int count = 0;
        literals = 0;
        int index = 0;
        while (index <= length - MinimumMatch) {
            uint word = ReadWord(block, index);
            int hash = Hash(word);
            int prior = _positions[hash] - 1;
            _positions[hash] = index + 1;
            if (prior < 0 || ReadWord(block, prior) != word) {
                index++;
                continue;
            }

            int match = 4;
            while (match < length - index && block[prior + match] == block[index + match]) match++;
            if (match < MinimumMatch) {
                index++;
                continue;
            }

            int literalLength = index - anchor;
            Buffer.BlockCopy(block, anchor, _payload, LiteralHeaderSize + literals, literalLength);
            literals += literalLength;
            // Offset values greater than three encode an explicit distance, independent of prior blocks.
            _sequences[count++] = new Sequence(literalLength, match, index - prior + 3);
            anchor = index + match;
            for (index++; index < anchor && index <= length - MinimumMatch; index++) {
                _positions[Hash(ReadWord(block, index))] = index + 1;
            }
            index = anchor;
        }

        if (count > 0) {
            int tail = length - anchor;
            Buffer.BlockCopy(block, anchor, _payload, LiteralHeaderSize + literals, tail);
            literals += tail;
        }
        return count;
    }

    private static uint ReadWord(byte[] block, int position) =>
        (uint)(block[position] | block[position + 1] << 8 | block[position + 2] << 16 | block[position + 3] << 24);

    private static int Hash(uint word) => (int)(unchecked(word * 0x9E3779B1u) >> (32 - HashBits));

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
        private readonly byte[,] _previous;

        internal SequenceStates(ZstandardFseTable decode) {
            _decode = decode;
            _previous = new byte[decode.Symbols.Max() + 1, decode.Symbols.Length];
            for (int state = 0; state < decode.Symbols.Length; state++) {
                int start = decode.Baselines[state];
                int end = start + (1 << decode.Bits[state]);
                for (int next = start; next < end; next++) _previous[decode.Symbols[state], next] = (byte)state;
            }
        }

        internal int AccuracyLog => _decode.AccuracyLog;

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
