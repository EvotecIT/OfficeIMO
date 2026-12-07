using System.Buffers.Binary;

namespace OfficeIMO.Archives.Compression;

internal sealed partial class ZstandardBlockEncoder {
    private const int HashBits = 16;
    private const int HashLength = sizeof(uint);

    private int Append(byte[] block, int length) {
        int maximum = 2 * _window + block.Length + 1;
        if (_end + length > maximum) {
            Buffer.BlockCopy(_history, _window, _history, 0, _end - _window);
            _end -= _window;
            for (int i = 0; i < _heads.Length; i++) _heads[i] = Math.Max(0, _heads[i] - _window);
            for (int i = 0; i < _previous.Length; i++) _previous[i] = Math.Max(0, _previous[i] - _window);
        }
        if (_end + length > _history.Length)
            Array.Resize(ref _history, Math.Min(maximum, Math.Max(_end + length, _history.Length * 2)));
        if (_end + length > _previous.Length && _previous.Length < _window)
            Array.Resize(ref _previous, Math.Min(_window, _previous.Length * 2));

        int start = _end;
        Buffer.BlockCopy(block, 0, _history, start, length);
        _end += length;
        for (int i = Math.Max(1, start - HashLength + 1); i < start && i + HashLength <= _end; i++) Insert(i);
        return start;
    }

    private void IndexUniform(int start) {
        if (start + HashLength > _end) return;
        Insert(start);
        int last = _end - HashLength;
        if (last > start) Insert(last);
    }

    private int FindSequences(int start, ref RepeatOffsets repeats, out int literals) {
        int anchor = start;
        int count = 0;
        literals = 0;
        int index = start;
        while (index <= _end - _minimumMatch) {
            int bestLength = _minimumMatch - 1;
            int bestDistance = 0;
            int candidate = Insert(index);
            int limit = Math.Max(1, index - _window + 1);
            int maximum = _end - index;
            for (int depth = 0; candidate >= limit && depth < _searchDepth; depth++) {
                if (_history[candidate + bestLength] == _history[index + bestLength]
                    && Word(candidate) == Word(index)) {
                    int length = MatchLength(candidate, index, maximum);
                    if (length > bestLength) {
                        bestLength = length;
                        bestDistance = index - candidate;
                        if (length == maximum) break;
                    }
                }
                if (candidate == limit) break;
                candidate = _previous[candidate & (_previous.Length - 1)];
            }
            if (bestDistance == 0) {
                index++;
                continue;
            }

            int literalLength = index - anchor;
            Buffer.BlockCopy(_history, anchor, _literals, literals, literalLength);
            literals += literalLength;
            int offset = repeats.Encode(bestDistance, literalLength);
            _sequences[count] = new Sequence(literalLength, bestLength, offset);
            _literalCodes[count] = (byte)Code(ZstandardSequenceTables.LiteralLengthBaselines, literalLength);
            _matchCodes[count] = (byte)Code(ZstandardSequenceTables.MatchLengthBaselines, bestLength);
            _offsetCodes[count] = (byte)ZstandardDecoder.HighBit((uint)offset);
            count++;

            anchor = index + bestLength;
            for (int pos = index + 1; pos < anchor && pos + HashLength <= _end; pos += _insertStride)
                Insert(pos);
            index = anchor;
        }

        for (; index + HashLength <= _end; index++) Insert(index);
        int tail = _end - anchor;
        Buffer.BlockCopy(_history, anchor, _literals, literals, tail);
        literals += tail;
        return count;
    }

    private int Insert(int position) {
        int hash = (int)(unchecked(Word(position) * 0x9E3779B1u) >> (32 - HashBits));
        int prior = _heads[hash];
        _heads[hash] = position;
        _previous[position & (_previous.Length - 1)] = prior;
        return prior;
    }

    private uint Word(int position) =>
        BinaryPrimitives.ReadUInt32LittleEndian(_history.AsSpan(position, HashLength));

    private int MatchLength(int candidate, int index, int maximum) {
        int length = HashLength;
        while (length <= maximum - sizeof(ulong)
            && BinaryPrimitives.ReadUInt64LittleEndian(_history.AsSpan(candidate + length, sizeof(ulong)))
                == BinaryPrimitives.ReadUInt64LittleEndian(_history.AsSpan(index + length, sizeof(ulong)))) {
            length += sizeof(ulong);
        }
        while (length < maximum && _history[candidate + length] == _history[index + length]) length++;
        return length;
    }

    private struct RepeatOffsets {
        private int _first;
        private int _second;
        private int _third;

        internal RepeatOffsets(int first, int second, int third) {
            _first = first;
            _second = second;
            _third = third;
        }

        internal int Encode(int distance, int literals) {
            bool followsMatch = literals == 0;
            if (!followsMatch && distance == _first) return 1;
            if (distance == _second) {
                _second = _first;
                _first = distance;
                return followsMatch ? 1 : 2;
            }
            int code = distance == _third ? (followsMatch ? 2 : 3)
                : followsMatch && distance == _first - 1 ? 3 : distance + 3;
            _third = _second;
            _second = _first;
            _first = distance;
            return code;
        }
    }
}
