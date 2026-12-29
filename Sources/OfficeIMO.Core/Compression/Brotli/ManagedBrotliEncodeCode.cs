namespace OfficeIMO.Compression;

/// <summary>Builds deterministic, canonical codes for one alphabet and writes their RFC 7932 representation.</summary>
internal sealed class ManagedBrotliEncodeCode {
    private const int LongestCode = 15, LongestLengthCode = 5;
    private static readonly byte[] LengthOrder = { 1, 2, 3, 4, 0, 5, 17, 6, 16, 7, 8, 9, 10, 11, 12, 13, 14, 15 };
    // The fixed code for the lengths of the code length code, from 0 to 5: the value in the low 4 bits and its width above.
    private static readonly byte[] LengthLengths = { 0x20, 0x47, 0x33, 0x22, 0x21, 0x4F };

    private readonly byte[] _lengths;
    private readonly int[] _simple = new int[4];
    // The code lengths as symbols of the code length code, with the extra bits of a repeat above them.
    private readonly ushort[] _tokens;
    private readonly int[] _tokenCounts = new int[18];
    private readonly byte[] _tokenLengths = new byte[18];
    private readonly int[] _tokenCodes = new int[18];
    private int _symbols, _tokenCount;

    internal ManagedBrotliEncodeCode(int alphabet) {
        Counts = new int[alphabet];
        Codes = new int[alphabet];
        _lengths = new byte[alphabet];
        _tokens = new ushort[alphabet];
    }

    /// <summary>How often each symbol occurs, for <see cref="Build"/>.</summary>
    internal int[] Counts { get; }

    /// <summary>For each symbol its code, with the first bit lowest, and the code's length in the upper half.</summary>
    internal int[] Codes { get; }

    /// <summary>Builds the codes for <see cref="Counts"/> and returns how many bits their description and all symbols take.</summary>
    internal long Build() {
        int[] counts = Counts;
        _symbols = 0;
        for (int symbol = 0; symbol < counts.Length; symbol++) {
            if (counts[symbol] == 0) continue;
            if (_symbols < _simple.Length) _simple[_symbols] = symbol;
            _symbols++;
        }
        Array.Clear(_lengths, 0, _lengths.Length);
        Array.Clear(Codes, 0, Codes.Length);
        if (_symbols <= 1) {
            if (_symbols == 0) _simple[0] = 0;
            _symbols = 1;
            return 4 + Width(_lengths.Length - 1);
        }

        HuffmanLengths.Build(counts, _lengths, LongestCode);
        AssignCodes(_lengths, Codes);
        long bits = _symbols <= 4 ? 4 + _symbols * Width(_lengths.Length - 1) + (_symbols == 4 ? 1 : 0) : DescribeLengths();
        for (int symbol = 0; symbol < counts.Length; symbol++) bits += (long)counts[symbol] * _lengths[symbol];
        return bits;
    }

    private static void AssignCodes(byte[] lengths, int[] codes) {
        Span<int> next = stackalloc int[LongestCode + 2];
        next.Clear();
        // Each length starts with the number of codes that are one shorter, except that unused symbols have none.
        foreach (byte length in lengths) next[length + 1]++;
        next[1] = 0;
        for (int length = 1; length <= LongestCode; length++) next[length] = (next[length - 1] + next[length]) << 1;
        for (int symbol = 0; symbol < lengths.Length; symbol++) {
            int length = lengths[symbol];
            codes[symbol] = length == 0 ? 0 : ManagedBrotliPrefixCode.Reverse(next[length]++, length) | length << 16;
        }
    }

    /// <summary>Turns the lengths into tokens, builds the code for these and returns the size of the description in bits.</summary>
    private long DescribeLengths() {
        Array.Clear(_tokenCounts, 0, _tokenCounts.Length);
        _tokenCount = 0;
        int last = _lengths.Length - 1;
        while (_lengths[last] == 0) last--;
        long bits = 2;
        int previous = 8;
        for (int index = 0; index <= last; ) {
            int length = _lengths[index], start = index;
            while (index <= last && _lengths[index] == length) index++;
            int run = index - start;
            if (length == 0) {
                bits += AddRun(17, 3, run, 0);
                continue;
            }
            if (length != previous) {
                AddToken(length, 0);
                run--;
            }
            previous = length;
            bits += AddRun(16, 2, run, length);
        }

        int used = 0;
        foreach (int count in _tokenCounts) {
            if (count != 0) used++;
        }
        Array.Clear(_tokenLengths, 0, _tokenLengths.Length);
        Array.Clear(_tokenCodes, 0, _tokenCodes.Length);
        if (used == 1) {
            // A single symbol takes no bits. Its length only marks it, and the reader goes through all the others.
            _tokenLengths[Array.FindIndex(_tokenCounts, count => count != 0)] = 4;
        } else {
            HuffmanLengths.Build(_tokenCounts, _tokenLengths, LongestLengthCode);
            AssignCodes(_tokenLengths, _tokenCodes);
            for (int symbol = 0; symbol < _tokenCounts.Length; symbol++) bits += (long)_tokenCounts[symbol] * _tokenLengths[symbol];
        }
        for (int index = Skipped(), space = 32; index < LengthOrder.Length && space > 0; index++) {
            int length = _tokenLengths[LengthOrder[index]];
            bits += LengthLengths[length] >> 4;
            if (length != 0) space -= 32 >> length;
        }
        return bits;
    }

    private void AddToken(int symbol, int extra) {
        _tokens[_tokenCount++] = (ushort)(symbol | extra << 8);
        _tokenCounts[symbol]++;
    }

    /// <summary>Adds a run of a length, using repeats where they are shorter, and returns their extra bits. Repeats that follow
    /// each other are the digits of one count, highest first.</summary>
    private int AddRun(int repeat, int extraBits, int run, int length) {
        if (run < 3) {
            for (; run > 0; run--) AddToken(length, 0);
            return 0;
        }
        int digits = 0, mask = (1 << extraBits) - 1;
        for (int left = run - 3; ; left = (left >> extraBits) - 1) {
            digits++;
            if (left >> extraBits == 0) break;
        }
        for (int digit = digits - 1; digit >= 0; digit--) {
            int left = run - 3;
            for (int step = 0; step < digit; step++) left = (left >> extraBits) - 1;
            AddToken(repeat, left & mask);
        }
        return digits * extraBits;
    }

    /// <summary>How many of the first code length code lengths are left out: none, two or three zeros.</summary>
    private int Skipped() => _tokenLengths[1] != 0 || _tokenLengths[2] != 0 ? 0 : _tokenLengths[3] != 0 ? 2 : 3;

    internal void WriteDescription(ManagedBrotliBitWriter bits) {
        if (_symbols <= 4) {
            bits.Write(1 | (_symbols - 1) << 2, 4);
            int width = Width(_lengths.Length - 1);
            // Shorter codes come first. There are at most four symbols, so a pass for each length is all the sorting needed.
            for (int length = 0; length <= 3; length++) {
                for (int index = 0; index < _symbols; index++) {
                    if (_lengths[_simple[index]] == length) bits.Write(_simple[index], width);
                }
            }
            if (_symbols == 4) bits.Write(_lengths[_simple[0]] == 2 && _lengths[_simple[1]] == 2 && _lengths[_simple[2]] == 2 ? 0 : 1, 1);
            return;
        }

        int skipped = Skipped();
        bits.Write(skipped, 2);
        for (int index = skipped, space = 32; index < LengthOrder.Length && space > 0; index++) {
            int length = _tokenLengths[LengthOrder[index]], code = LengthLengths[length];
            bits.Write(code & 15, code >> 4);
            if (length != 0) space -= 32 >> length;
        }
        for (int index = 0; index < _tokenCount; index++) {
            int symbol = _tokens[index] & 0xFF, code = _tokenCodes[symbol];
            bits.Write(code & 0xFFFF, code >> 16);
            if (symbol >= 16) bits.Write(_tokens[index] >> 8, symbol - 14);
        }
    }

    private static int Width(int value) {
        int width = 0;
        while (value > 0) { width++; value >>= 1; }
        return width;
    }
}
