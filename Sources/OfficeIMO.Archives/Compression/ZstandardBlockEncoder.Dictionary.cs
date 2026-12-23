namespace OfficeIMO.Archives.Compression;

internal sealed partial class ZstandardBlockEncoder {
    private ZstandardDictionaryData? _dictionary;
    // The tables just after the dictionary was indexed, so a new input can start from them without indexing it again.
    private (int[] Long, int[] Short, int[] Chain) _indexed;

    private static int[] Copy(int[] table) => (int[])table.Clone();

    /// <summary>Starts a new input from the dictionary, as a new frame does, reusing this encoder's buffers.</summary>
    internal void RestartFromDictionary() {
        ZstandardDictionaryData dictionary = _dictionary ?? throw new InvalidOperationException("The encoder has no dictionary.");
        int prefix = Math.Min(dictionary.Content.Length, _window);
        if (_source.Length < prefix + _blockSize + Slack) _source = ArchiveBuffers.Allocate(prefix + _blockSize + Slack);
        Buffer.BlockCopy(dictionary.Content, dictionary.Content.Length - prefix, _source, 0, prefix);
        _end = prefix;
        _base = 1;
        Array.Copy(_indexed.Long, _long, _long.Length);
        Array.Copy(_indexed.Short, _short, _short.Length);
        Array.Copy(_indexed.Chain, _chain, _chain.Length);
        int[] repeats = dictionary.Repeats;
        _repeats = new RepeatOffsets(repeats[0], repeats[1], repeats[2]);
        _lastTree = dictionary.Huffman is { } huffman ? LiteralTreeFrom(huffman) : null;
        _lastLiterals = dictionary.LiteralLengths is { } literals ? new SequenceStates(literals) : null;
        _lastOffsets = dictionary.Offsets is { } offsets ? new SequenceStates(offsets) : null;
        _lastMatches = dictionary.MatchLengths is { } matches ? new SequenceStates(matches) : null;
    }

    /// <summary>When set, every encoded block adds its literal bytes and sequence codes here.</summary>
    internal DictionaryStatistics? Statistics { get; set; }

    /// <summary>Symbol counts over the blocks of a set of samples, from which a dictionary's tables are built.</summary>
    internal sealed class DictionaryStatistics {
        internal int[] Literals { get; } = new int[256];
        internal int[] LiteralLengths { get; } = new int[LiteralAlphabet];
        internal int[] MatchLengths { get; } = new int[MatchAlphabet];
        internal int[] Offsets { get; } = new int[OffsetAlphabet];

        internal void Add(ZstandardBlockEncoder encoder, int sequences, int literals) {
            for (int index = 0; index < literals; index++) Literals[encoder._literals[index]]++;
            if (sequences == 0) return;
            AddCounts(LiteralLengths, encoder._literalLengthCounts);
            AddCounts(MatchLengths, encoder._matchLengthCounts);
            AddCounts(Offsets, encoder._offsetCounts);
        }

        private static void AddCounts(int[] total, int[] block) {
            for (int symbol = 0; symbol < total.Length; symbol++) total[symbol] += block[symbol];
        }
    }

    /// <summary>The entropy section of a dictionary (RFC 8878, section 5): the literals Huffman tree, then the offset,
    /// match length and literal length FSE tables. Every symbol gets a code, one count added to each, so a block can
    /// always repeat these tables.</summary>
    internal static byte[] DescribeDictionaryTables(DictionaryStatistics statistics) {
        LiteralTree tree = DictionaryLiteralTree(statistics.Literals);
        var output = new MemoryStream();
        output.Write(tree.Description, 0, tree.Description.Length);
        WriteTable(output, statistics.Offsets, 8);
        WriteTable(output, statistics.MatchLengths, 9);
        WriteTable(output, statistics.LiteralLengths, 9);
        return output.ToArray();
    }

    private static LiteralTree DictionaryLiteralTree(int[] counts) {
        var smoothed = new int[counts.Length];
        for (int symbol = 0; symbol < counts.Length; symbol++) smoothed[symbol] = counts[symbol] + 1;
        // 255 weights are described compressed, which must fit in 128 bytes; flattening the counts shortens the
        // description at a small cost in code lengths until it does.
        for (int shift = 0; shift < 31; shift++) {
            var frequencies = new int[smoothed.Length];
            for (int symbol = 0; symbol < smoothed.Length; symbol++) frequencies[symbol] = (smoothed[symbol] >> shift) + 1;
            if (BuildLiteralTree(frequencies) is { } tree) return tree;
        }
        // Equal counts, as when the samples left no literals, give every symbol the same weight, which the compressed
        // description can't express. Counts falling from 256 to 1 give several code lengths and a description that fits.
        var fallback = new int[counts.Length];
        for (int symbol = 0; symbol < fallback.Length; symbol++) fallback[symbol] = fallback.Length - symbol;
        return BuildLiteralTree(fallback) ?? throw new InvalidOperationException("No describable literal tree was found.");
    }

    private static void WriteTable(MemoryStream output, int[] counts, int log) {
        // Proportional rounding multiplies each count by the table size, so large counts are scaled down first.
        long sum = 0;
        foreach (int count in counts) sum += count;
        int shift = 0;
        while (sum >> shift > 1 << 20) shift++;
        var frequencies = new int[counts.Length];
        int total = 0;
        for (int symbol = 0; symbol < counts.Length; symbol++) {
            frequencies[symbol] = (counts[symbol] >> shift) + 1;
            total += frequencies[symbol];
        }
        byte[] header = BuildTable(frequencies, total, counts.Length, log).Header;
        output.Write(header, 0, header.Length);
    }
}
