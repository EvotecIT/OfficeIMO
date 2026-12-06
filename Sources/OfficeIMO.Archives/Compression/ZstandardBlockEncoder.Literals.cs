namespace OfficeIMO.Archives.Compression;

internal sealed partial class ZstandardBlockEncoder {
    private LiteralTree? _lastTree;

    private sealed record LiteralTree(byte[] Lengths, ushort[] Codes, byte[] Description);
    private sealed record LiteralEncoding(LiteralTree Tree, int Type, int Header, int[] StreamSizes, int Size);

    private int WriteLiterals(int count, out LiteralTree? selected) {
        selected = _lastTree;
        int header = count < 32 ? 1 : count < 4096 ? 2 : 3;
        int rawSize = header + count;
        LiteralEncoding? encoding = null;
        if (count >= 8) {
            var frequencies = new int[256];
            int used = 0;
            for (int i = 0; i < count; i++) {
                if (frequencies[_literals[i]]++ == 0) used++;
            }
            if (used == 1) {
                WriteRawHeader(count, 1, header);
                _payload[header] = _literals[0];
                return header + 1;
            }
            if (_lastTree != null) encoding = PriceLiterals(_lastTree, count, 3);
            // An uncompressed header alone may cost more than the entropy it removes from tiny sections.
            if (count >= 24) {
                LiteralTree? tree = BuildLiteralTree(frequencies);
                LiteralEncoding? fresh = tree != null ? PriceLiterals(tree, count, 2) : null;
                if (fresh != null && (encoding == null || fresh.Size < encoding.Size)) encoding = fresh;
            }
        }
        if (encoding != null && encoding.Size < rawSize) {
            selected = encoding.Tree;
            return WriteHuffmanLiterals(encoding, count);
        }
        WriteRawHeader(count, 0, header);
        Buffer.BlockCopy(_literals, 0, _payload, header, count);
        return rawSize;
    }

    private void WriteRawHeader(int count, int type, int bytes) {
        int value = bytes switch {
            1 => count << 3,
            2 => count << 4 | 4,
            _ => count << 4 | 12
        };
        WriteField(0, bytes, (uint)(type | value));
    }

    private LiteralEncoding? PriceLiterals(LiteralTree tree, int count, int type) {
        int streams = count <= 1023 ? 1 : 4;
        int segment = streams == 1 ? count : (count + 3) / 4;
        int[] sizes = new int[streams];
        int packed = (type == 2 ? tree.Description.Length : 0) + (streams == 4 ? 6 : 0);
        for (int stream = 0; stream < streams; stream++) {
            int bits = 1;
            int start = segment * stream;
            for (int index = start; index < Math.Min(count, start + segment); index++) {
                int length = tree.Lengths[_literals[index]];
                if (length == 0) return null;
                bits += length;
            }
            sizes[stream] = (bits + 7) / 8;
            packed += sizes[stream];
        }
        int header = streams == 1 ? 3 : count < 16384 && packed < 16384 ? 4 : 5;
        if (header == 3 && packed >= 1024) return null;
        return new LiteralEncoding(tree, type, header, sizes, packed + header);
    }

    private int WriteHuffmanLiterals(LiteralEncoding encoding, int count) {
        int sizeFormat = encoding.Header == 3 ? 0 : encoding.Header - 2;
        int sizeBits = encoding.Header == 3 ? 10 : encoding.Header == 4 ? 14 : 18;
        int packed = encoding.Size - encoding.Header;
        ulong header = (uint)(encoding.Type | sizeFormat << 2 | count << 4) | ((ulong)packed << (4 + sizeBits));
        WriteField(0, encoding.Header, header);
        int cursor = encoding.Header;
        LiteralTree tree = encoding.Tree;
        if (encoding.Type == 2) {
            Buffer.BlockCopy(tree.Description, 0, _payload, cursor, tree.Description.Length);
            cursor += tree.Description.Length;
        }

        int streams = encoding.StreamSizes.Length;
        if (streams == 4) {
            for (int index = 0; index < 3; index++) WriteField(cursor + 2 * index, 2, (uint)encoding.StreamSizes[index]);
            cursor += 6;
        }
        int segment = streams == 1 ? count : (count + 3) / 4;
        for (int stream = 0; stream < streams; stream++) {
            int start = stream * segment;
            var bits = new SequenceBits(_payload, cursor);
            for (int index = Math.Min(count, start + segment) - 1; index >= start; index--) {
                byte symbol = _literals[index];
                bits.Add(tree.Codes[symbol], tree.Lengths[symbol]);
            }
            cursor = bits.Finish();
        }
        return cursor;
    }

    private void WriteField(int position, int bytes, ulong value) {
        for (int index = 0; index < bytes; index++) _payload[position + index] = (byte)(value >> (index * 8));
    }

    private static LiteralTree? BuildLiteralTree(int[] frequencies) {
        var lengths = new byte[256];
        ArchiveHuffman.BuildLengths(frequencies, lengths, 11);
        int maxLength = lengths.Max();
        int last = Array.FindLastIndex(lengths, length => length != 0);
        var weights = new byte[last];
        var codes = new ushort[256];
        int position = 0;
        for (int length = maxLength; length > 0; length--) {
            int weight = maxLength + 1 - length;
            int span = 1 << (weight - 1);
            for (int symbol = 0; symbol <= last; symbol++) {
                if (lengths[symbol] != length) continue;
                codes[symbol] = (ushort)(position >> (weight - 1));
                position += span;
                if (symbol < last) weights[symbol] = (byte)weight;
            }
        }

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
