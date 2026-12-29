using static OfficeIMO.Compression.ManagedBrotliData;

namespace OfficeIMO.Compression;

/// <summary>Prefix codes and switching state that reset at each compressed meta-block.</summary>
internal sealed class ManagedBrotliMetaBlock {
    private readonly BlockTypes _literal, _command, _distance;
    private readonly int _postfix, _direct;
    private readonly byte[] _modes;
    private readonly int[] _uniform;
    private readonly byte[]? _literalMap, _distanceMap;
    private readonly ManagedBrotliPrefixCode[] _literals, _commands, _distances;

    internal ManagedBrotliMetaBlock(ManagedBrotliBitReader input, ManagedBrotliTables tables, Action<long>? chargeWork) {
        Tables = tables;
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
        ManagedBrotliTables.Fill(ref tables.Literals, _literals);
        ManagedBrotliTables.Fill(ref tables.Commands, _commands);
        ManagedBrotliTables.Fill(ref tables.Distances, _distances);
        _uniform = UniformTrees(_literalMap, _literal.Count);
    }

    internal ManagedBrotliTables Tables { get; }
    internal BlockTypes LiteralTypes => _literal;
    internal BlockTypes CommandTypes => _command;
    internal BlockTypes DistanceTypes => _distance;
    internal byte[]? LiteralMap => _literalMap;
    internal byte[]? DistanceMap => _distanceMap;

    /// <summary>The tree of a literal block type that uses the same one in every context, or -1.</summary>
    internal int UniformLiteralTree(int type) => _uniform[type];
    internal byte[] LastContexts(int type) => LiteralContexts.Last[_modes[type]];
    internal byte[] PreviousContexts(int type) => LiteralContexts.Previous[_modes[type]];
    internal ManagedBrotliPrefixCode LiteralCode(int tree) => _literals[tree];
    internal ManagedBrotliPrefixCode CommandCode(int tree) => _commands[tree];
    internal ManagedBrotliPrefixCode DistanceCode(int tree) => _distances[tree];

    private static int[] UniformTrees(byte[]? map, int types) {
        var trees = new int[types];
        if (map == null) return trees;
        for (int type = 0; type < types; type++) {
            var contexts = new ReadOnlySpan<byte>(map, type << 6, 64);
            byte tree = contexts[0];
            trees[type] = tree;
            foreach (byte other in contexts) {
                if (other != tree) trees[type] = -1;
            }
        }
        return trees;
    }

    /// <summary>One of the distances next to the last two.</summary>
    internal static int NearDistance(int code, int last, int second) {
        int adjustment = code < 10 ? code - 4 : code - 10;
        int delta = 1 + (adjustment >> 1);
        return (code < 10 ? last : second) + ((adjustment & 1) == 0 ? -delta : delta);
    }

    /// <summary>The distance of a code from 16 on, whose extra bits are taken from <paramref name="bits"/>.</summary>
    internal int Distance(int code, ref ulong bits, ref int available) {
        int shifted = code - 16 - _direct;
        if (shifted < 0) return code - 15;
        int high = shifted >> _postfix;
        int low = shifted & ((1 << _postfix) - 1);
        int extra = 1 + (high >> 1);
        int offset = ((2 + (high & 1)) << extra) - 4 + (int)(bits & ((1UL << extra) - 1));
        bits >>= extra;
        available -= extra;
        return (offset << _postfix) + low + _direct + 1;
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
        if (code < 16) return NearDistance(code, recent[0], recent[1]);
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

    internal sealed class BlockTypes {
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
        internal int Current => _current;

        /// <summary>How many elements are left of the current block. A meta-block is too short to use up a single type.</summary>
        internal int Left {
            get => _types == null ? int.MaxValue : _remaining;
            set => _remaining = value;
        }

        internal void Switch(ManagedBrotliBitReader input) {
            int code = _types!.Decode(input);
            int next = code == 0 ? _previous : code == 1 ? (_current + 1) % Count : code - 2;
            _previous = _current;
            _current = next;
            _remaining = ReadLength(input);
        }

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
            if (_remaining == 0) Switch(input);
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

/// <summary>The lookup tables of a meta-block's codes, one after another per category. The next meta-block reuses the arrays.</summary>
internal sealed class ManagedBrotliTables {
    internal ushort[] Literals = Array.Empty<ushort>();
    internal ushort[] Commands = Array.Empty<ushort>();
    internal ushort[] Distances = Array.Empty<ushort>();

    internal static void Fill(ref ushort[] tables, ManagedBrotliPrefixCode[] codes) {
        int length = codes.Length * ManagedBrotliPrefixCode.TableSize;
        if (tables.Length < length) tables = new ushort[length];
        for (int code = 0; code < codes.Length; code++) codes[code].WriteTable(tables, code * ManagedBrotliPrefixCode.TableSize);
    }
}
