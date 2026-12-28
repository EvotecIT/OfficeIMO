using static OfficeIMO.Compression.ManagedBrotliData;

namespace OfficeIMO.Compression;

/// <summary>Prefix codes and switching state that reset at each compressed meta-block.</summary>
internal sealed class ManagedBrotliMetaBlock {
    private readonly BlockTypes _literal, _command, _distance;
    private readonly int _postfix, _direct;
    private readonly byte[] _modes;
    private readonly byte[]? _literalMap, _distanceMap;
    private readonly ManagedBrotliPrefixCode[] _literals, _commands, _distances;

    internal ManagedBrotliMetaBlock(ManagedBrotliBitReader input, Action<long>? chargeWork) {
        _literal = new BlockTypes(input, chargeWork);
        _command = new BlockTypes(input, chargeWork);
        _distance = new BlockTypes(input, chargeWork);
        _postfix = input.Read(2);
        _direct = input.Read(4) << _postfix;
        _modes = new byte[_literal.Count];
        for (int i = 0; i < _modes.Length; i++) _modes[i] = (byte)input.Read(2);
        int literalTrees = ReadCount(input);
        _literalMap = ReadMap(input, literalTrees, 64 * _literal.Count, chargeWork);
        int distanceTrees = ReadCount(input);
        _distanceMap = ReadMap(input, distanceTrees, 4 * _distance.Count, chargeWork);
        _literals = ReadCodes(input, literalTrees, 256, chargeWork);
        _commands = ReadCodes(input, _command.Count, 704, chargeWork);
        _distances = ReadCodes(input, distanceTrees, 16 + _direct + (48 << _postfix), chargeWork);
    }

    internal int ReadCommand(ManagedBrotliBitReader input, out int insert, out int copy) {
        int symbol = _commands[_command.Next(input)].Decode(input);
        int insertCode = InsertGroup[symbol >> 6] + ((symbol >> 3) & 7);
        int copyCode = CopyGroup[symbol >> 6] + (symbol & 7);
        insert = InsertBase[insertCode] + input.Read(InsertExtra[insertCode]);
        copy = CopyBase[copyCode] + input.Read(CopyExtra[copyCode]);
        return symbol;
    }

    internal void ReadLiterals(ManagedBrotliBitReader input, byte[] output, int offset, int count, byte last, byte previous) {
        int end = offset + count;
        while (offset < end) {
            int stop = offset + _literal.Next(input, end - offset, out int type);
            if (_literalMap == null) {
                ManagedBrotliPrefixCode code = _literals[0];
                while (offset < stop) output[offset++] = (byte)code.Decode(input);
                continue;
            }
            byte[] lastContext = LiteralContexts.Last[_modes[type]], previousContext = LiteralContexts.Previous[_modes[type]];
            int map = type << 6;
            while (offset < stop) {
                byte value = (byte)_literals[_literalMap[map | lastContext[last] | previousContext[previous]]].Decode(input);
                output[offset++] = value;
                previous = last;
                last = value;
            }
        }
    }

    internal int ReadDistance(ManagedBrotliBitReader input, int copyLength, int[] recent, out bool push) {
        int type = _distance.Next(input);
        int tree = _distanceMap == null ? 0 : _distanceMap[(type << 2) | Math.Min(3, copyLength - 2)];
        int code = _distances[tree].Decode(input);
        push = code != 0;
        if (code < 4) return recent[code];
        if (code < 16) {
            int adjustment = code < 10 ? code - 4 : code - 10;
            int delta = 1 + (adjustment >> 1);
            return recent[code < 10 ? 0 : 1] + ((adjustment & 1) == 0 ? -delta : delta);
        }
        int shifted = code - 16 - _direct;
        if (shifted < 0) return code - 15;

        int high = shifted >> _postfix;
        int low = shifted & ((1 << _postfix) - 1);
        int extra = 1 + (high >> 1);
        int offset = ((2 + (high & 1)) << extra) - 4;
        return ((offset + input.Read(extra)) << _postfix) + low + _direct + 1;
    }

    private static int ReadCount(ManagedBrotliBitReader input) {
        if (input.Read(1) == 0) return 1;
        int width = input.Read(3);
        return (1 << width) + input.Read(width) + 1;
    }

    private static ManagedBrotliPrefixCode[] ReadCodes(ManagedBrotliBitReader input, int count, int alphabet, Action<long>? chargeWork) {
        var result = new ManagedBrotliPrefixCode[count];
        for (int i = 0; i < result.Length; i++) result[i] = ReadCode(input, alphabet, chargeWork);
        return result;
    }

    private static ManagedBrotliPrefixCode ReadCode(ManagedBrotliBitReader input, int alphabet, Action<long>? chargeWork) {
        chargeWork?.Invoke(alphabet);
        return ManagedBrotliPrefixCode.Read(input, alphabet);
    }

    private static byte[]? ReadMap(ManagedBrotliBitReader input, int trees, int size, Action<long>? chargeWork) {
        if (trees == 1) return null;
        chargeWork?.Invoke(size);
        var map = new byte[size];
        int runBits = input.Read(1) == 0 ? 0 : input.Read(4) + 1;
        var code = ReadCode(input, trees + runBits, chargeWork);
        int position = 0;
        while (position < map.Length) {
            int value = code.Decode(input);
            if (value == 0) {
                position++;
            } else if (value <= runBits) {
                int run = (1 << value) + input.Read(value);
                if (run > map.Length - position) throw input.Invalid("a zero run inside the context map");
                position += run;
            } else {
                map[position++] = (byte)(value - runBits);
            }
        }

        if (input.Read(1) != 0) {
            var order = new byte[trees];
            for (int i = 0; i < order.Length; i++) order[i] = (byte)i;
            for (int i = 0; i < map.Length; i++) {
                int index = map[i];
                byte tree = order[index];
                if (index != 0) {
                    chargeWork?.Invoke(index);
                    Array.Copy(order, 0, order, 1, index);
                    order[0] = tree;
                }
                map[i] = tree;
            }
        }

        return map;
    }

    private sealed class BlockTypes {
        private readonly ManagedBrotliPrefixCode? _types, _counts;
        private int _current, _previous = 1, _remaining;

        internal BlockTypes(ManagedBrotliBitReader input, Action<long>? chargeWork) {
            Count = ReadCount(input);
            if (Count == 1) return;
            _types = ReadCode(input, Count + 2, chargeWork);
            _counts = ReadCode(input, BlockBase.Length, chargeWork);
            _remaining = ReadLength(input);
        }

        internal int Count { get; }

        internal int Next(ManagedBrotliBitReader input) {
            Next(input, 1, out int type);
            return type;
        }

        /// <summary>Returns how many of the next <paramref name="count"/> elements, at least one, have the same block type.</summary>
        internal int Next(ManagedBrotliBitReader input, int count, out int type) {
            if (_types == null) {
                type = 0;
                return count;
            }
            if (_remaining == 0) {
                int code = _types.Decode(input);
                int next = code == 0 ? _previous : code == 1 ? (_current + 1) % Count : code - 2;
                _previous = _current;
                _current = next;
                _remaining = ReadLength(input);
            }
            count = Math.Min(count, _remaining);
            _remaining -= count;
            type = _current;
            return count;
        }

        private int ReadLength(ManagedBrotliBitReader input) {
            int code = _counts!.Decode(input);
            return BlockBase[code] + input.Read(BlockExtra[code]);
        }
    }
}
