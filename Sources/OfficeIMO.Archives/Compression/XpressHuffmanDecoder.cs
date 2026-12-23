namespace OfficeIMO.Archives.Compression;

/// <summary>Decodes one LZ77+Huffman block of up to 64 KiB ([MS-XCA] 2.1 and 2.2). The decoder holds no history between
/// blocks and is not thread-safe.</summary>
internal sealed class XpressHuffmanDecoder {
    internal const int MaximumBlock = 65536;
    private const int Symbols = 512, LengthBytes = Symbols / 2, MaximumBits = 15, TableBits = 11;

    // Codes of up to TableBits resolve in one lookup. Each entry holds the symbol above its four-bit code length.
    private readonly ushort[] _table = new ushort[1 << TableBits];
    private readonly ushort[] _sorted = new ushort[Symbols];
    private readonly int[] _firstCode = new int[MaximumBits + 1], _firstIndex = new int[MaximumBits + 1], _counts = new int[MaximumBits + 1];

    /// <summary>Fills <paramref name="size"/> bytes of <paramref name="output"/>, or returns false when the block is damaged.</summary>
    internal bool TryDecode(byte[] input, int count, byte[] output, int size) {
        if (count <= LengthBytes || !BuildTable(input)) return false;
        int position = LengthBytes, written = 0;
        uint bits = (uint)(Next(input, count, ref position) << 16 | Next(input, count, ref position));
        int extra = 16;
        while (written < size) {
            int entry = _table[bits >> (32 - TableBits)];
            if (entry == 0) entry = LongCode((int)(bits >> (32 - MaximumBits)));
            Skip(entry & 15);
            int symbol = entry >> 4;
            if (symbol < 256) {
                output[written++] = (byte)symbol;
                if (position > count + 4) return false;
                continue;
            }

            int length = symbol & 15, distanceBits = (symbol >> 4) & 15;
            if (length == 15) {
                // Long lengths sit between the 16-bit words of the bit stream.
                if (position >= count) return false;
                length = input[position++];
                if (length == 255) {
                    if (position > count - 2) return false;
                    length = ArchiveLittleEndian.Read16(input, position);
                    position += 2;
                    if (length < 15) return false;
                } else {
                    length += 15;
                }
            }
            length += 3;
            int distance = 1 << distanceBits;
            if (distanceBits != 0) distance += (int)(bits >> (32 - distanceBits));
            Skip(distanceBits);
            // The bit reader runs up to two words ahead of the symbols that remain.
            if (distance > written || length > size - written || position > count + 4) return false;
            if (distance >= length) {
                Buffer.BlockCopy(output, written - distance, output, written, length);
                written += length;
            } else {
                for (int end = written + length; written < end; written++) output[written] = output[written - distance];
            }
        }
        return true;

        void Skip(int used) {
            bits <<= used;
            extra -= used;
            if (extra >= 0) return;
            bits |= (uint)Next(input, count, ref position) << -extra;
            extra += 16;
        }
    }

    private static int Next(byte[] input, int count, ref int position) {
        int value = position <= count - 2 ? ArchiveLittleEndian.Read16(input, position) : 0;
        position += 2;
        return value;
    }

    private int LongCode(int code) {
        for (int length = TableBits + 1; length < MaximumBits; length++) {
            int offset = (code >> (MaximumBits - length)) - _firstCode[length];
            if (offset < _counts[length]) return _sorted[_firstIndex[length] + offset] << 4 | length;
        }
        // The code lengths describe a complete tree, so anything longer is a 15-bit code.
        return _sorted[_firstIndex[MaximumBits] + code - _firstCode[MaximumBits]] << 4 | MaximumBits;
    }

    /// <summary>Builds the canonical code: lengths ascending, then symbols ascending. The lengths must use the whole code space.</summary>
    private bool BuildTable(byte[] lengths) {
        Array.Clear(_counts, 0, _counts.Length);
        for (int index = 0; index < LengthBytes; index++) {
            _counts[lengths[index] & 15]++;
            _counts[lengths[index] >> 4]++;
        }
        _counts[0] = 0;
        int code = 0, sorted = 0;
        for (int length = 1; length <= MaximumBits; length++) {
            code <<= 1;
            _firstCode[length] = code;
            _firstIndex[length] = sorted;
            code += _counts[length];
            sorted += _counts[length];
            if (code > 1 << length) return false;
        }
        if (code != 1 << MaximumBits) return false;

        Span<int> next = stackalloc int[MaximumBits + 1];
        _firstIndex.AsSpan().CopyTo(next);
        for (int symbol = 0; symbol < Symbols; symbol++) {
            int length = lengths[symbol >> 1] >> ((symbol & 1) << 2) & 15;
            if (length != 0) _sorted[next[length]++] = (ushort)symbol;
        }
        int filled = 0;
        for (int length = 1; length <= TableBits; length++) {
            int run = 1 << (TableBits - length);
            for (int index = 0; index < _counts[length]; index++, filled += run)
                _table.AsSpan(filled, run).Fill((ushort)(_sorted[_firstIndex[length] + index] << 4 | length));
        }
        _table.AsSpan(filled).Clear();
        return true;
    }
}
