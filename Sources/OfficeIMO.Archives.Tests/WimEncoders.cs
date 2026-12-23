namespace OfficeIMO.Archives.Tests;

/// <summary>Compresses single WIM chunks for tests, from [MS-XCA] and [MS-PATCH]. Ratio is not a goal; reaching every
/// construct a decoder has to understand is.</summary>
internal static class WimEncoders {
    /// <summary>LZ77+Huffman ([MS-XCA] 2.1.4): a table of code lengths, then one bit stream with long lengths in between.</summary>
    internal static byte[] Xpress(byte[] data) {
        List<(int Literal, int Length, int Distance)> tokens = Parse(data, 65535, data.Length);
        var frequencies = new int[512];
        foreach (var token in tokens) frequencies[Symbol(token)]++;
        frequencies[256]++;
        var lengths = new byte[512];
        ArchiveHuffman.BuildLengths(frequencies, lengths, 15);
        int[] codes = Codes(lengths, 15);

        var output = new List<byte>();
        for (int symbol = 0; symbol < 512; symbol += 2) output.Add((byte)(lengths[symbol] | lengths[symbol + 1] << 4));
        // The decoder reads two words ahead, so the bytes of a long length follow the two words that are still open.
        int first = output.Count, second = first + 2, word = 0, free = 16;
        output.AddRange(new byte[4]);
        void Bits(int count, int value) {
            if (free >= count) { free -= count; word = word << count | value; return; }
            Put(first, word << free | value >> (count - free));
            free += 16 - count;
            first = second; second = output.Count;
            output.AddRange(new byte[2]);
            word = value & ((1 << (16 - free)) - 1);
        }
        void Put(int position, int value) { output[position] = (byte)value; output[position + 1] = (byte)(value >> 8); }

        foreach (var token in tokens) {
            int symbol = Symbol(token);
            Bits(lengths[symbol], codes[symbol]);
            if (token.Length == 0) continue;
            int length = token.Length - 3;
            if (length >= 15) {
                if (length - 15 < 255) output.Add((byte)(length - 15));
                else { output.Add(255); output.Add((byte)length); output.Add((byte)(length >> 8)); }
            }
            int high = HighBit(token.Distance);
            Bits(high, token.Distance - (1 << high));
        }
        Bits(lengths[256], codes[256]);
        Put(first, word << free);
        return output.ToArray();

        static int Symbol((int Literal, int Length, int Distance) token) =>
            token.Length == 0 ? token.Literal : 256 + Math.Min(token.Length - 3, 15) + 16 * HighBit(token.Distance);
    }

    /// <summary>LZX as WIM uses it. Each block takes <paramref name="blockSize"/> bytes, and the block types take turns.</summary>
    internal static byte[] Lzx(byte[] data, int blockSize, params int[] blockTypes) {
        byte[] source = (byte[])data.Clone();
        TranslateCalls(source);
        var writer = new LzxWriter();
        byte[] main = new byte[496], footers = new byte[249];
        var recent = new[] { 1, 1, 1 };
        for (int start = 0, block = 0; start < source.Length; start += blockSize, block++) {
            int size = Math.Min(blockSize, source.Length - start), type = blockTypes[block % blockTypes.Length];
            writer.Bits(3, type);
            writer.Bits(1, size == 32768 ? 1 : 0);
            if (size != 32768) writer.Bits(16, size);
            if (type == 3) writer.Stored(source, start, size, recent);
            else Compressed(writer, source, start, size, type == 2, main, footers, recent);
        }
        return writer.Finish();
    }

    private static void Compressed(LzxWriter writer, byte[] source, int start, int size, bool aligned, byte[] main, byte[] footers, int[] recent) {
        var coded = new List<(int Main, int Footer, int Slot, int Position)>();
        int[] mainCounts = new int[496], footerCounts = new int[249], alignedCounts = new int[8];
        foreach (var (literal, length, distance) in Parse(source, 32765, 257, start, size)) {
            if (length == 0) { mainCounts[literal]++; coded.Add((literal, -1, 0, 0)); continue; }
            int repeated = Array.IndexOf(recent, distance), slot, position = 0;
            if (repeated >= 0) {
                slot = repeated;
                (recent[0], recent[repeated]) = (recent[repeated], recent[0]);
            } else {
                (recent[2], recent[1], recent[0]) = (recent[1], recent[0], distance);
                position = distance + 2;
                int high = HighBit(position);
                slot = position < 4 ? position : 2 * high + (position >> (high - 1) & 1);
            }
            int header = Math.Min(length - 2, 7), symbol = 256 + slot * 8 + header, footer = header == 7 ? length - 9 : -1;
            mainCounts[symbol]++;
            if (footer >= 0) footerCounts[footer]++;
            if (aligned && Extra(slot) >= 3) alignedCounts[position & 7]++;
            coded.Add((symbol, footer, slot, position));
        }

        var alignedLengths = new byte[8];
        if (aligned) {
            ArchiveHuffman.BuildLengths(alignedCounts, alignedLengths, 7);
            foreach (byte length in alignedLengths) writer.Bits(3, length);
        }
        byte[] nextMain = new byte[496], nextFooters = new byte[249];
        ArchiveHuffman.BuildLengths(mainCounts, nextMain, 16);
        if (footerCounts.Any(count => count != 0)) ArchiveHuffman.BuildLengths(footerCounts, nextFooters, 16);
        PathLengths(writer, main, nextMain, 0, 256);
        PathLengths(writer, main, nextMain, 256, 496);
        PathLengths(writer, footers, nextFooters, 0, 249);
        nextMain.CopyTo(main, 0);
        nextFooters.CopyTo(footers, 0);

        int[] mainCodes = Codes(main, 16), footerCodes = Codes(footers, 16), alignedCodes = Codes(alignedLengths, 16);
        foreach (var (symbol, footer, slot, position) in coded) {
            writer.Bits(main[symbol], mainCodes[symbol]);
            if (footer >= 0) writer.Bits(footers[footer], footerCodes[footer]);
            int extra = Extra(slot), low = position & ((1 << extra) - 1);
            if (aligned && extra >= 3) {
                writer.Bits(extra - 3, low >> 3);
                writer.Bits(alignedLengths[low & 7], alignedCodes[low & 7]);
            } else writer.Bits(extra, low);
        }
    }

    private static int Extra(int slot) => slot < 4 ? 0 : slot / 2 - 1;

    /// <summary>Writes path lengths as differences from the previous block, using the zero-run and repeat codes where they fit.</summary>
    private static void PathLengths(LzxWriter writer, byte[] old, byte[] next, int start, int end) {
        var codes = new List<(int Code, int Bits, int Value, int Delta)>();
        for (int index = start; index < end;) {
            int run = 1, delta = (old[index] - next[index] + 17) % 17;
            while (index + run < end && next[index + run] == next[index]) run++;
            if (next[index] == 0 && run >= 20) { run = Math.Min(run, 51); codes.Add((18, 5, run - 20, -1)); }
            else if (next[index] == 0 && run >= 4) { run = Math.Min(run, 19); codes.Add((17, 4, run - 4, -1)); }
            else if (run >= 4) { run = Math.Min(run, 5); codes.Add((19, 1, run - 4, delta)); }
            else { run = 1; codes.Add((delta, 0, 0, -1)); }
            index += run;
        }
        var counts = new int[20];
        foreach (var code in codes) { counts[code.Code]++; if (code.Delta >= 0) counts[code.Delta]++; }
        var lengths = new byte[20];
        ArchiveHuffman.BuildLengths(counts, lengths, 15);
        foreach (byte length in lengths) writer.Bits(4, length);
        int[] tree = Codes(lengths, 15);
        foreach (var (code, bits, value, delta) in codes) {
            writer.Bits(lengths[code], tree[code]);
            writer.Bits(bits, value);
            if (delta >= 0) writer.Bits(lengths[delta], tree[delta]);
        }
    }

    /// <summary>The E8 preprocessing of [MS-PATCH] 2.2.2 for a chunk at offset zero.</summary>
    private static void TranslateCalls(byte[] chunk) {
        const int fileSize = 12_000_000;
        for (int i = 0; i < chunk.Length - 10; i++) {
            if (chunk[i] != 0xE8) continue;
            int displacement = BitConverter.ToInt32(chunk, i + 1);
            long target = (long)i + displacement;
            if (target >= 0 && target < (long)fileSize + i)
                BitConverter.GetBytes(target >= fileSize ? displacement - fileSize : (int)target).CopyTo(chunk, i + 1);
            i += 4;
        }
    }

    private static List<(int Literal, int Length, int Distance)> Parse(byte[] data, int maximumDistance, int maximumLength,
        int start = 0, int size = -1) {
        int end = size < 0 ? data.Length : start + size;
        var tokens = new List<(int, int, int)>();
        var latest = new Dictionary<int, int>();
        int Key(int at) => data[at] | data[at + 1] << 8 | data[at + 2] << 16;
        for (int at = 0; at < start && at + 2 < end; at++) latest[Key(at)] = at;
        for (int position = start; position < end;) {
            int length = 0, distance = 0;
            if (position + 2 < end && latest.TryGetValue(Key(position), out int previous) && position - previous <= maximumDistance) {
                distance = position - previous;
                while (length < maximumLength && position + length < end && data[previous + length] == data[position + length]) length++;
            }
            int step = Math.Max(length, 1);
            tokens.Add(length == 0 ? (data[position], 0, 0) : (0, length, distance));
            for (int at = position; at < position + step && at + 2 < end; at++) latest[Key(at)] = at;
            position += step;
        }
        return tokens;
    }

    private static int HighBit(int value) { int bit = 0; while (value >> (bit + 1) != 0) bit++; return bit; }

    private static int[] Codes(byte[] lengths, int maximum) {
        var codes = new int[lengths.Length];
        for (int length = 1, code = 0; length <= maximum; length++, code <<= 1)
            for (int symbol = 0; symbol < lengths.Length; symbol++)
                if (lengths[symbol] == length) codes[symbol] = code++;
        return codes;
    }

    private sealed class LzxWriter {
        private readonly List<byte> _output = new();
        private ulong _word;
        private int _used;

        internal void Bits(int count, int value) {
            _word = _word << count | (uint)value;
            for (_used += count; _used >= 16; _used -= 16) { _output.Add((byte)(_word >> (_used - 16))); _output.Add((byte)(_word >> (_used - 8))); }
        }
        internal void Stored(byte[] data, int start, int size, int[] recent) {
            Bits(16 - _used, 0);
            foreach (int offset in recent) _output.AddRange(BitConverter.GetBytes(offset));
            _output.AddRange(data.Skip(start).Take(size));
            if ((size & 1) != 0) _output.Add(0);
        }
        internal byte[] Finish() {
            if (_used != 0) Bits(16 - _used, 0);
            return _output.ToArray();
        }
    }
}
