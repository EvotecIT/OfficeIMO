namespace OfficeIMO.Archives.Rar5;

/// <summary>Canonical Huffman alphabet with a short-prefix lookup and support for unused prefixes.</summary>
internal sealed class Rar5HuffmanTable {
    private const int MaxWidth = 15;
    private const int QuickWidth = 9;
    private const int QuickMask = (1 << QuickWidth) - 1;
    private readonly int[] _counts = new int[MaxWidth + 1];
    private readonly int[] _firstCodes = new int[MaxWidth + 1];
    private readonly int[] _firstIndices = new int[MaxWidth + 1];
    private readonly int[] _nextIndices = new int[MaxWidth + 1];
    private readonly ushort[] _quick = new ushort[1 << QuickWidth];
    private readonly int[] _symbols;
    private int _longest;

    internal Rar5HuffmanTable(int symbolCount) {
        _symbols = new int[symbolCount];
    }

    internal void Build(byte[] lengths, int offset) {
        Array.Clear(_counts, 0, _counts.Length);
        Array.Clear(_quick, 0, _quick.Length);
        _longest = 0;
        for (int symbol = 0; symbol < _symbols.Length; symbol++) {
            int width = lengths[offset + symbol];
            if (width == 0) continue;
            _counts[width]++;
            _longest = Math.Max(_longest, width);
        }

        int code = 0, index = 0;
        for (int width = 1; width <= _longest; width++) {
            code = (code + _counts[width - 1]) << 1;
            _firstCodes[width] = code;
            _firstIndices[width] = index;
            index += _counts[width];
            if (code + _counts[width] > (1 << width))
                throw new ArchiveCorruptionException("A RAR5 Huffman alphabet is oversubscribed.");
        }

        Array.Copy(_firstIndices, _nextIndices, _firstIndices.Length);
        for (int symbol = 0; symbol < _symbols.Length; symbol++) {
            int width = lengths[offset + symbol];
            if (width == 0) continue;
            int next = _nextIndices[width]++;
            _symbols[next] = symbol;
            if (width <= QuickWidth) AddQuickCode(width, _firstCodes[width] + next - _firstIndices[width], symbol);
        }
    }

    private void AddQuickCode(int width, int code, int symbol) {
        int suffixes = 1 << (QuickWidth - width);
        int start = code * suffixes;
        for (int i = 0; i < suffixes; i++) _quick[start + i] = (ushort)((width << QuickWidth) | symbol);
    }

    internal int Read(Rar5PackedReader reader) {
        int firstWidth = 1;
        if (reader.RemainingBits >= QuickWidth) {
            int quick = _quick[reader.Peek(QuickWidth)];
            if (quick != 0) {
                reader.Consume(quick >> QuickWidth);
                return quick & QuickMask;
            }
            firstWidth = QuickWidth + 1;
        }
        int widthLimit = Math.Min(reader.RemainingBits, _longest);
        if (widthLimit >= firstWidth) {
            int prefix = reader.Peek(widthLimit);
            for (int width = firstWidth; width <= widthLimit; width++) {
                int offset = (prefix >> (widthLimit - width)) - _firstCodes[width];
                if ((uint)offset >= (uint)_counts[width]) continue;
                reader.Consume(width);
                return _symbols[_firstIndices[width] + offset];
            }
        }
        throw new ArchiveCorruptionException("A RAR5 Huffman code is unassigned or crosses the compressed block's announced bits.");
    }
}
