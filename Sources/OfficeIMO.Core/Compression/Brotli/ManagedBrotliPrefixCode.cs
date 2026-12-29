namespace OfficeIMO.Compression;

/// <summary>Canonical prefix code with a short-code lookup and a compact long-code fallback.</summary>
internal sealed class ManagedBrotliPrefixCode {
    private static readonly byte[] LengthOrder = { 1, 2, 3, 4, 0, 5, 17, 6, 16, 7, 8, 9, 10, 11, 12, 13, 14, 15 };
    private const int LookupLimit = 10;
    /// <summary>The size of the tables that <see cref="WriteTable"/> fills, and what cuts a place in them out of the input.</summary>
    internal const int TableSize = 1 << LookupLimit, TableMask = TableSize - 1;
    /// <summary>The entry of a code that is longer than the lookup, which <see cref="DecodeLong"/> reads.</summary>
    internal const int LongCode = 0;
    private readonly int _single;
    private readonly int _lookupBits;
    private readonly ushort[]? _lookup, _symbols;
    private readonly int[]? _firstCode, _firstIndex, _counts;

    private ManagedBrotliPrefixCode(int single) => _single = single;

    private ManagedBrotliPrefixCode(byte[] lengths, int maximumLength, int symbolCount) {
        _lookupBits = Math.Min(LookupLimit, maximumLength);
        _lookup = new ushort[1 << _lookupBits];
        _symbols = new ushort[symbolCount];
        _firstCode = new int[maximumLength + 1];
        _firstIndex = new int[maximumLength + 1];
        _counts = new int[maximumLength + 1];
        foreach (byte length in lengths) {
            if (length != 0) _counts[length]++;
        }
        var assigned = new int[maximumLength + 1];
        for (int length = 1; length <= maximumLength; length++) {
            _firstCode[length] = (_firstCode[length - 1] + _counts[length - 1]) << 1;
            _firstIndex[length] = _firstIndex[length - 1] + _counts[length - 1];
        }
        for (int symbol = 0; symbol < lengths.Length; symbol++) {
            int length = lengths[symbol];
            if (length == 0) continue;
            int index = assigned[length]++;
            _symbols[_firstIndex[length] + index] = (ushort)symbol;
            if (length > _lookupBits) continue;
            int reversed = Reverse(_firstCode[length] + index, length);
            for (int slot = reversed; slot < _lookup.Length; slot += 1 << length) {
                _lookup[slot] = (ushort)((symbol << 4) | length);
            }
        }
    }

    /// <summary>Fills the table at <paramref name="start"/> with a symbol in the upper 12 bits and its code length in the lower 4,
    /// or <see cref="LongCode"/>.</summary>
    internal void WriteTable(ushort[] tables, int start) {
        var table = new Span<ushort>(tables, start, TableSize);
        if (_lookup == null) {
            table.Fill((ushort)(_single << 4));
            return;
        }
        for (int filled = 0; filled < TableSize; filled += _lookup.Length) _lookup.AsSpan().CopyTo(table.Slice(filled));
    }

    /// <summary>The symbol and code length, as in a table, at the start of <paramref name="bits"/>.</summary>
    internal int DecodeLong(ulong bits) {
        if (_lookup == null) return _single << 4;
        int code = Reverse((int)bits & ((1 << _lookupBits) - 1), _lookupBits);
        for (int length = _lookupBits + 1; length < _counts!.Length; length++) {
            code = (code << 1) | (int)(bits >> (length - 1) & 1);
            int index = code - _firstCode![length];
            if ((uint)index < (uint)_counts[length]) return _symbols![_firstIndex![length] + index] << 4 | length;
        }
        throw new InvalidOperationException("A complete prefix code has a symbol for every input.");
    }

    internal static int Reverse(int value, int bits) {
        int reversed = 0;
        for (int i = 0; i < bits; i++) {
            reversed = (reversed << 1) | (value & 1);
            value >>= 1;
        }
        return reversed;
    }

    internal int Decode(ManagedBrotliBitReader input) {
        if (_lookup == null) return _single;
        int prefix = input.Peek(_lookupBits);
        int hit = _lookup[prefix];
        if (hit != 0) {
            input.Drop(hit & 15);
            return hit >> 4;
        }
        int code = Reverse(prefix, _lookupBits);
        input.Drop(_lookupBits);
        for (int length = _lookupBits + 1; length < _counts!.Length; length++) {
            code = (code << 1) | input.Read(1);
            int index = code - _firstCode![length];
            if ((uint)index < (uint)_counts[length]) return _symbols![_firstIndex![length] + index];
        }
        throw input.Invalid("a valid prefix code");
    }

    internal static ManagedBrotliPrefixCode Read(ManagedBrotliBitReader input, int alphabet) {
        int skip = input.Read(2);
        return skip == 1 ? ReadSimple(input, alphabet) : ReadComplex(input, alphabet, skip);
    }

    private static ManagedBrotliPrefixCode ReadSimple(ManagedBrotliBitReader input, int alphabet) {
        int width = 0;
        for (int max = alphabet - 1; max > 0; max >>= 1) width++;
        int count = input.Read(2) + 1;
        var symbols = new int[count];
        for (int i = 0; i < count; i++) {
            long offset = input.Offset;
            int symbol = input.Read(width);
            if (symbol >= alphabet || Array.IndexOf(symbols, symbol, 0, i) >= 0)
                throw new ManagedBrotliFormatException(offset, "a distinct prefix symbol inside its alphabet");
            symbols[i] = symbol;
        }

        if (count == 1) return new ManagedBrotliPrefixCode(symbols[0]);
        bool skewed = count == 4 && input.Read(1) != 0;
        var lengths = new byte[alphabet];
        for (int i = 0; i < count; i++) {
            lengths[symbols[i]] = (byte)(skewed ? Math.Min(i + 1, 3) : count == 2 || (count == 3 && i == 0) ? 1 : 2);
        }
        return new ManagedBrotliPrefixCode(lengths, skewed ? 3 : count == 2 ? 1 : 2, count);
    }

    private static ManagedBrotliPrefixCode ReadComplex(ManagedBrotliBitReader input, int alphabet, int skip) {
        var lengthCodeSizes = new byte[18];
        int space = 32, single = -1, used = 0;
        for (int i = skip; i < LengthOrder.Length && space > 0; i++) {
            int length = ReadLengthCodeSize(input);
            if (length == 0) continue;
            space -= 32 >> length;
            single = LengthOrder[i];
            lengthCodeSizes[single] = (byte)length;
            used++;
        }

        if (used == 0 || (used != 1 && space != 0)) throw input.Invalid("a complete code-length prefix code");
        var lengthCode = used == 1
            ? new ManagedBrotliPrefixCode(single)
            : new ManagedBrotliPrefixCode(lengthCodeSizes, 5, used);

        var lengths = new byte[alphabet];
        int position = 0, previousLength = 8, previousSymbol = -1, previousRepeat = 0;
        int maximumLength = 0;
        space = 32768;
        used = 0;
        while (position < alphabet && space > 0) {
            int symbol = lengthCode.Decode(input);
            int length = symbol, count = 1;
            if (symbol >= 16) {
                int extra = symbol == 16 ? 2 : 3;
                length = symbol == 16 ? previousLength : 0;
                int repeat = input.Read(extra) + 3;
                if (previousSymbol == symbol) repeat += (previousRepeat - 2) << extra;
                count = repeat - (previousSymbol == symbol ? previousRepeat : 0);
                previousRepeat = repeat;
            }
            previousSymbol = symbol;
            if (count > alphabet - position) throw input.Invalid("code lengths within the alphabet");
            if (length == 0) {
                position += count;
                continue;
            }
            previousLength = length;
            maximumLength = Math.Max(maximumLength, length);
            space -= (32768 >> length) * count;
            used += count;
            for (int i = 0; i < count; i++) lengths[position++] = (byte)length;
        }

        if (space != 0 || used < 2) throw input.Invalid("a complete prefix code");
        return new ManagedBrotliPrefixCode(lengths, maximumLength, used);
    }

    private static int ReadLengthCodeSize(ManagedBrotliBitReader input) {
        switch (input.Read(2)) {
            case 0: return 0;
            case 1: return 4;
            case 2: return 3;
            default:
                if (input.Read(1) == 0) return 2;
                return input.Read(1) == 0 ? 1 : 5;
        }
    }
}
