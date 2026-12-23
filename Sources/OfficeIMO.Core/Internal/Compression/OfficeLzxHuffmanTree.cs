namespace OfficeIMO;

/// <summary>
/// Immutable canonical Huffman decoder reconstructed from LZX path lengths.
/// </summary>
internal sealed class OfficeLzxHuffmanTree {
    private const int MaximumPathLength = 16;
    private const int TableBits = 10;
    private readonly int[] _counts;
    private readonly int[] _firstCodes;
    private readonly int[] _firstSymbolIndexes;
    private readonly int[] _symbols;
    // Paths of up to TableBits resolve in one lookup: the symbol above its five-bit length, or zero for a longer path.
    private readonly ushort[] _table = new ushort[1 << TableBits];

    private OfficeLzxHuffmanTree(int[] counts, int[] firstCodes, int[] firstSymbolIndexes, int[] symbols) {
        _counts = counts;
        _firstCodes = firstCodes;
        _firstSymbolIndexes = firstSymbolIndexes;
        _symbols = symbols;
        for (int length = 1; length <= TableBits; length++) {
            int run = 1 << (TableBits - length);
            for (int index = 0; index < counts[length]; index++)
                _table.AsSpan((firstCodes[length] + index) * run, run).Fill((ushort)(symbols[firstSymbolIndexes[length] + index] << 5 | length));
        }
    }

    internal static OfficeLzxHuffmanTree Empty { get; } = new OfficeLzxHuffmanTree(
        new int[MaximumPathLength + 1],
        new int[MaximumPathLength + 1],
        new int[MaximumPathLength + 1],
        Array.Empty<int>());

    internal static OfficeLzxHuffmanTree Create(byte[] pathLengths, bool allowEmpty, string treeName) {
        ArgumentNullException.ThrowIfNull(pathLengths);
        ArgumentNullException.ThrowIfNull(treeName);

        var counts = new int[MaximumPathLength + 1];
        for (int symbol = 0; symbol < pathLengths.Length; symbol++) {
            int length = pathLengths[symbol];
            if (length < 0 || length > MaximumPathLength) {
                throw Corrupt(treeName + " tree contains an invalid path length.");
            }
            if (length != 0) counts[length]++;
        }

        int symbolCount = counts.Sum();
        if (symbolCount == 0) {
            if (allowEmpty) return Empty;
            throw Corrupt(treeName + " tree is empty.");
        }
        if (symbolCount == 1) {
            throw Corrupt(treeName + " tree contains only one symbol.");
        }

        var firstCodes = new int[MaximumPathLength + 1];
        var firstSymbolIndexes = new int[MaximumPathLength + 1];
        int code = 0;
        int symbolIndex = 0;
        for (int length = 1; length <= MaximumPathLength; length++) {
            code = checked((code + counts[length - 1]) << 1);
            firstCodes[length] = code;
            firstSymbolIndexes[length] = symbolIndex;
            if (code + counts[length] > 1 << length) {
                throw Corrupt(treeName + " tree is oversubscribed.");
            }
            symbolIndex += counts[length];
        }

        var symbols = new int[symbolCount];
        var nextIndexes = (int[])firstSymbolIndexes.Clone();
        for (int symbol = 0; symbol < pathLengths.Length; symbol++) {
            int length = pathLengths[symbol];
            if (length != 0) symbols[nextIndexes[length]++] = symbol;
        }
        return new OfficeLzxHuffmanTree(counts, firstCodes, firstSymbolIndexes, symbols);
    }

    internal int Decode(OfficeLzxBitReader reader) {
        ArgumentNullException.ThrowIfNull(reader);
        if (_symbols.Length == 0) throw Corrupt("The LZX stream uses an empty Huffman tree.");

        int entry = _table[reader.PeekBits(TableBits)];
        if (entry != 0) {
            reader.ReadBits(entry & 31);
            return entry >> 5;
        }

        int code = 0;
        for (int length = 1; length <= MaximumPathLength; length++) {
            code = checked((code << 1) | (int)reader.ReadBits(1));
            int offset = code - _firstCodes[length];
            if ((uint)offset < (uint)_counts[length]) {
                return _symbols[_firstSymbolIndexes[length] + offset];
            }
        }
        throw Corrupt("The LZX stream contains a Huffman code that is absent from its tree.");
    }

    private static OfficeLzxException Corrupt(string message) =>
        new OfficeLzxException("LZX_CORRUPT", message);
}
