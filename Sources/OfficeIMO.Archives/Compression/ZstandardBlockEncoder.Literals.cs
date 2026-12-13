namespace OfficeIMO.Archives.Compression;

internal sealed partial class ZstandardBlockEncoder {
    private LiteralTree? _lastTree;

    private readonly int[] _literalFrequencies = new int[256];
    private readonly int[] _countLanes = new int[4 * 256];

    /// <summary>A literal Huffman code: per symbol, its code in the low half and its length in the upper half.</summary>
    private sealed record LiteralTree(byte[] Lengths, int[] Codes, byte[] Description);

    private int WriteLiterals(int count, out LiteralTree? selected) {
        selected = _lastTree;
        int header = count < 32 ? 1 : count < 4096 ? 2 : 3;
        int rawSize = header + count;
        if (count >= 8) {
            int[] frequencies = _literalFrequencies;
            // A long run of literals that looks random in a few samples is stored without counting all of it.
            if (count >= 4 * SampleSize) {
                Array.Clear(frequencies, 0, frequencies.Length);
                for (int sample = 0; sample < 4; sample++) Count(_literals, sample * (count / 4), SampleSize, frequencies);
                if (Entropy(frequencies, 4 * SampleSize) >= SampledRandomBits) goto Raw;
            }
            Array.Clear(frequencies, 0, frequencies.Length);
            Count(_literals, 0, count, frequencies);
            // A code saves under one percent when the bytes are this close to random.
            if (count >= 4096 && Entropy(frequencies, count) >= RandomBits) goto Raw;
            int used = 0;
            foreach (int frequency in frequencies) {
                if (frequency != 0) used++;
            }
            if (used == 1) {
                WriteRawHeader(count, 1, header);
                _payload[header] = _literals[0];
                return header + 1;
            }

            LiteralTree? tree = null;
            int type = 0;
            long best = rawSize;
            if (_lastTree != null) Consider(_lastTree, 3, Estimate(_lastTree, frequencies, count, 0));
            // An uncompressed header alone may cost more than the entropy it removes from tiny sections.
            if (count >= 24) {
                LiteralTree? fresh = BuildLiteralTree(frequencies);
                if (fresh != null) Consider(fresh, 2, Estimate(fresh, frequencies, count, fresh.Description.Length));
            }
            if (tree != null) {
                int written = WriteHuffmanLiterals(tree, type, count, (int)best);
                if (written > 0 && written < rawSize) {
                    selected = tree;
                    return written;
                }
            }

            void Consider(LiteralTree candidate, int candidateType, long size) {
                if (size >= best) return;
                tree = candidate;
                type = candidateType;
                best = size;
            }
        }
    Raw:
        WriteRawHeader(count, 0, header);
        Buffer.BlockCopy(_literals, 0, _payload, header, count);
        return rawSize;
    }

    private const int SampleSize = 1024;
    private const double RandomBits = 7.92;
    // Small samples underestimate entropy by about 255 / (2 n ln 2) bits, so the sampled threshold is lower.
    private const double SampledRandomBits = 7.85;

    /// <summary>Adds the byte counts of a range, spreading consecutive bytes over four tables so repeats don't wait on each other.</summary>
    private void Count(byte[] data, int start, int count, int[] frequencies) {
        int[] lanes = _countLanes;
        Array.Clear(lanes, 0, lanes.Length);
        int index = start;
        int end = start + count;
        for (; index <= end - 4; index += 4) {
            lanes[data[index]]++;
            lanes[256 + data[index + 1]]++;
            lanes[512 + data[index + 2]]++;
            lanes[768 + data[index + 3]]++;
        }
        for (; index < end; index++) lanes[data[index]]++;
        for (int symbol = 0; symbol < 256; symbol++)
            frequencies[symbol] += lanes[symbol] + lanes[256 + symbol] + lanes[512 + symbol] + lanes[768 + symbol];
    }

    /// <summary>The Shannon entropy, in bits per byte, of bytes with these counts.</summary>
    private static double Entropy(int[] frequencies, int total) {
        double sum = 0;
        foreach (int frequency in frequencies) {
            if (frequency != 0) sum += frequency * Math.Log(frequency);
        }
        return (Math.Log(total) - sum / total) / Math.Log(2);
    }

    private void WriteRawHeader(int count, int type, int bytes) {
        int value = bytes switch {
            1 => count << 3,
            2 => count << 4 | 4,
            _ => count << 4 | 12
        };
        WriteField(0, bytes, (uint)(type | value));
    }

    /// <summary>An upper bound on the encoded section's size, header included; long.MaxValue when a literal has no code.</summary>
    private static long Estimate(LiteralTree tree, int[] frequencies, int count, int description) {
        long bits = 0;
        byte[] lengths = tree.Lengths;
        for (int symbol = 0; symbol < frequencies.Length; symbol++) {
            int frequency = frequencies[symbol];
            if (frequency == 0) continue;
            if (lengths[symbol] == 0) return long.MaxValue;
            bits += (long)frequency * lengths[symbol];
        }
        int streams = count <= 1023 ? 1 : 4;
        // Each stream ends with a marker bit and rounds up to whole bytes.
        long packed = description + (streams == 4 ? 6 : 0) + bits / 8 + streams;
        return packed + LiteralHeaderSize(count, packed);
    }

    private static int LiteralHeaderSize(int count, long packed) =>
        count <= 1023 ? (packed < 1024 ? 3 : int.MaxValue / 2) : count < 16384 && packed < 16384 ? 4 : 5;

    /// <summary>Writes the streams, then the header sized from <paramref name="bound"/>; returns 0 when they don't fit it.</summary>
    private int WriteHuffmanLiterals(LiteralTree tree, int type, int count, int bound) {
        int streams = count <= 1023 ? 1 : 4;
        // The bound includes a header of at least three bytes, so what remains bounds the packed streams.
        int headerSize = LiteralHeaderSize(count, bound - 3);
        int cursor = headerSize;
        if (type == 2) {
            Buffer.BlockCopy(tree.Description, 0, _payload, cursor, tree.Description.Length);
            cursor += tree.Description.Length;
        }
        int jumps = cursor;
        if (streams == 4) cursor += 6;
        int segment = streams == 1 ? count : (count + 3) / 4;
        int[] codes = tree.Codes;
        for (int stream = 0; stream < streams; stream++) {
            int start = stream * segment;
            int streamStart = cursor;
            cursor = WriteHuffmanStream(codes, start, Math.Min(count, start + segment), cursor);
            if (stream < 3 && streams == 4) WriteField(jumps + 2 * stream, 2, (uint)(cursor - streamStart));
        }
        int packed = cursor - headerSize;
        if (cursor > bound) return 0;
        int sizeFormat = headerSize == 3 ? 0 : headerSize - 2;
        int sizeBits = headerSize == 3 ? 10 : headerSize == 4 ? 14 : 18;
        ulong header = (uint)(type | sizeFormat << 2 | count << 4) | ((ulong)packed << (4 + sizeBits));
        WriteField(0, headerSize, header);
        return cursor;
    }

    private void WriteField(int position, int bytes, ulong value) {
        for (int index = 0; index < bytes; index++) _payload[position + index] = (byte)(value >> (index * 8));
    }

    private static LiteralTree? BuildLiteralTree(int[] frequencies) {
        var lengths = new byte[256];
        ArchiveHuffman.BuildLengths(frequencies, lengths, 11);
        return LiteralTreeFrom(lengths, describe: true);
    }

    /// <summary>The code a dictionary's Huffman table gives each literal, to repeat in a block.</summary>
    private static LiteralTree LiteralTreeFrom(ZstandardHuffmanTable table) {
        var lengths = new byte[256];
        for (int state = 0; state < table.Symbols.Length; state++) lengths[table.Symbols[state]] = table.Lengths[state];
        return LiteralTreeFrom(lengths, describe: false)!;
    }

    /// <summary>Canonical codes for these lengths, assigned in the order the decoder fills its table: longest codes
    /// first, then by symbol.</summary>
    private static LiteralTree? LiteralTreeFrom(byte[] lengths, bool describe) {
        int maxLength = lengths.Max();
        int last = Array.FindLastIndex(lengths, length => length != 0);
        var weights = new byte[last];
        var codes = new int[256];
        int position = 0;
        for (int length = maxLength; length > 0; length--) {
            int weight = maxLength + 1 - length;
            int span = 1 << (weight - 1);
            for (int symbol = 0; symbol <= last; symbol++) {
                if (lengths[symbol] != length) continue;
                codes[symbol] = position >> (weight - 1) | length << 16;
                position += span;
                if (symbol < last) weights[symbol] = (byte)weight;
            }
        }

        if (!describe) return new LiteralTree(lengths, codes, Array.Empty<byte>());
        byte[]? description = last <= 128 ? DescribeRawWeights(weights) : DescribeCompressedWeights(weights);
        return description != null ? new LiteralTree(lengths, codes, description) : null;
    }

    private static byte[] DescribeRawWeights(byte[] weights) {
        var description = new byte[1 + (weights.Length + 1) / 2];
        description[0] = (byte)(127 + weights.Length);
        for (int i = 0; i < weights.Length; i++)
            description[1 + i / 2] |= (byte)(weights[i] << ((i & 1) == 0 ? 4 : 0));
        return description;
    }

    private static byte[]? DescribeCompressedWeights(byte[] weights) {
        var frequencies = new int[12];
        int used = 0;
        foreach (byte weight in weights) {
            if (frequencies[weight]++ == 0) used++;
        }
        if (used < 2) return null;
        TableEncoding table = BuildTable(frequencies, weights.Length, used, 6);
        var description = new byte[weights.Length + table.Header.Length + 4];
        Buffer.BlockCopy(table.Header, 0, description, 1, table.Header.Length);
        var bits = new SequenceBits(description, 1 + table.Header.Length);
        SequenceStates states = table.States;
        // The reader detects the end by failing to transition from the first of the two terminal states.
        int last = weights.Length - 1;
        Span<int> state = stackalloc int[2];
        state[last & 1] = states.TerminalState(weights[last], needsBits: false);
        state[(last - 1) & 1] = states.TerminalState(weights[last - 1], needsBits: true);
        for (int index = last - 2; index >= 0; index--) {
            int parity = index & 1;
            state[parity] = states.Precede(weights[index], state[parity], true, ref bits);
        }
        bits.Add(state[1], states.AccuracyLog);
        bits.Add(state[0], states.AccuracyLog);
        int size = bits.Finish();
        if (size > 128) return null;
        description[0] = (byte)(size - 1);
        Array.Resize(ref description, size);
        return description;
    }
}
