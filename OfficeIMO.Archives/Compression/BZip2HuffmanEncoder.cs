namespace OfficeIMO.Archives.Compression;

/// <summary>Emits the fixed two-table bzip2 profile using frequency-ranked canonical code lengths.</summary>
internal sealed class BZip2HuffmanEncoder {
    private const int AlphabetCapacity = 258;
    private const int SelectorGroupSize = 50;
    private readonly int[] _frequencies = new int[AlphabetCapacity];
    private readonly int[] _symbolsByFrequency = new int[AlphabetCapacity];
    private readonly int[] _lengths = new int[AlphabetCapacity];
    private readonly uint[] _codes = new uint[AlphabetCapacity];
    private readonly IComparer<int> _frequencyOrder;

    internal BZip2HuffmanEncoder() => _frequencyOrder = Comparer<int>.Create(CompareFrequency);

    internal void Reset() => Array.Clear(_frequencies, 0, _frequencies.Length);

    internal void Count(int symbol) => _frequencies[symbol]++;

    internal static int MaximumEncodedBits(int symbolCount) {
        int selectors = (symbolCount + SelectorGroupSize - 1) / SelectorGroupSize;
        // Each table has a five-bit starting width and at most one two-bit change per symbol.
        int table = 5 + 3 * AlphabetCapacity;
        // Adjacent widths for an alphabet of at most 258 symbols use at most nine bits per token.
        return 3 + 15 + selectors + 2 * table + 9 * symbolCount;
    }

    internal void Write(BZip2BitEncoder output, ushort[] symbols, int count, int alphabetSize, CancellationToken token) {
        BuildTable(alphabetSize);
        int selectors = (count + SelectorGroupSize - 1) / SelectorGroupSize;
        output.Write(2, 3);
        output.Write((uint)selectors, 15);
        for (int i = 0; i < selectors; i++) output.Write(0, 1); // Always select table zero.
        WriteLengths(output, alphabetSize);
        WriteLengths(output, alphabetSize);
        for (int i = 0; i < count; i++) {
            if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
            int symbol = symbols[i];
            output.Write(_codes[symbol], _lengths[symbol]);
        }
    }

    private void BuildTable(int alphabetSize) {
        int shortLength = 1;
        while ((1 << (shortLength + 1)) <= alphabetSize) shortLength++;
        int shortCount = (1 << (shortLength + 1)) - alphabetSize;
        for (int symbol = 0; symbol < alphabetSize; symbol++) _symbolsByFrequency[symbol] = symbol;
        Array.Sort(_symbolsByFrequency, 0, alphabetSize, _frequencyOrder);
        for (int i = 0; i < alphabetSize; i++) {
            _lengths[_symbolsByFrequency[i]] = i < shortCount ? shortLength : shortLength + 1;
        }

        // A complete canonical tree uses both adjacent widths, or only the shorter width at a power of two.
        uint code = 0;
        for (int length = shortLength; length <= shortLength + 1; length++) {
            for (int symbol = 0; symbol < alphabetSize; symbol++) {
                if (_lengths[symbol] == length) _codes[symbol] = code++;
            }
            code <<= 1;
        }
    }

    private void WriteLengths(BZip2BitEncoder output, int alphabetSize) {
        int current = _lengths[0];
        output.Write((uint)current, 5);
        for (int symbol = 0; symbol < alphabetSize; symbol++) {
            int length = _lengths[symbol];
            if (length != current) {
                output.Write(length > current ? 2U : 3U, 2);
                current = length;
            }
            output.Write(0, 1);
        }
    }

    private int CompareFrequency(int left, int right) {
        int byFrequency = _frequencies[right].CompareTo(_frequencies[left]);
        return byFrequency == 0 ? left.CompareTo(right) : byFrequency;
    }
}
