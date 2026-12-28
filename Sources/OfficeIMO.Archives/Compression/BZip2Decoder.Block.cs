namespace OfficeIMO.Archives.Compression;

internal sealed partial class BZip2Decoder {
    private const int GroupSize = 50;
    private const int MaximumTrees = 6;
    private const int MaximumSelectors = (1 << 15) - 1;
    private const int MaximumCodeLength = 20;
    private const int FastBits = 10;
    private const int AlphabetCapacity = 258;

    private byte[] _column = Array.Empty<byte>();
    private int[] _next = Array.Empty<int>();
    private byte[] _selectors = Array.Empty<byte>();
    private readonly byte[] _symbols = new byte[256];
    private readonly int[] _occurrences = new int[256];
    private readonly HuffmanTable?[] _trees = new HuffmanTable?[MaximumTrees];
    private readonly byte[] _lengths = new byte[AlphabetCapacity];

    private uint DecodeBlock(int blockCapacity) {
        long crcOffset = _input.Offset;
        uint expectedCrc = _input.Read(32, "the block checksum");
        long randomizationOffset = _input.Offset;
        if (_input.Read(1, "the block randomization flag") != 0)
            throw ArchiveUnsupported.Create(ArchiveUnsupported.RandomizedBZip2,
                $"Legacy randomized bzip2 blocks are unsupported (byte {randomizationOffset}).");

        long originOffset = _input.Offset;
        int origin = (int)_input.Read(24, "the block transform origin");
        if (origin >= blockCapacity) throw Corrupt(originOffset, "a transform origin within the declared block capacity");
        int length = DecodeColumn(blockCapacity);
        if (origin >= length) throw Corrupt(originOffset, "a transform origin within the decoded block");

        _blockCrc = BZip2Crc.Begin();
        InvertBlock(origin, length);
        FlushOutput();
        uint actualCrc = BZip2Crc.Complete(_blockCrc);
        if (actualCrc != expectedCrc) throw Corrupt(crcOffset, "the block checksum");
        return actualCrc;
    }

    private int DecodeColumn(int blockCapacity) {
        Array.Clear(_occurrences, 0, _occurrences.Length);
        _columnUncharged = true;
        _chargedRuns = 0;
        int byteCount = ReadSymbolMap();
        int endOfBlock = byteCount + 1;
        long countsOffset = _input.Offset;
        int treeCount = (int)_input.Read(3, "the Huffman tree count");
        if (treeCount < 2 || treeCount > MaximumTrees)
            throw Corrupt(countsOffset, "between two and six Huffman trees");
        long selectorOffset = _input.Offset;
        int selectorCount = (int)_input.Read(15, "the Huffman selector count");
        if (selectorCount == 0) throw Corrupt(selectorOffset, "at least one Huffman selector");

        ReadSelectors(treeCount, selectorCount);
        ReadTrees(treeCount, byteCount + 2);

        int length = 0, runLength = 0, runWeight = 1;
        int selectorIndex = 1, tokensLeft = GroupSize;
        HuffmanTable tree = _trees[_selectors[0]]!;

        while (true) {
            long tokenOffset = _input.Offset;
            if (tokensLeft == 0) {
                if (selectorIndex == selectorCount)
                    throw Corrupt(tokenOffset, "a Huffman selector for the next group of tokens");
                tree = _trees[_selectors[selectorIndex++]]!;
                tokensLeft = GroupSize;
            }
            tokensLeft--;

            int symbol = tree.Read(_input, tokenOffset);
            if (symbol < 2) {
                // RUNA and RUNB are bijective base-two digits one and two, least significant digit first.
                int digit = symbol + 1;
                if (runWeight > (blockCapacity - length - runLength) / digit)
                    throw Corrupt(tokenOffset, "a zero run within the declared block capacity");
                runLength += runWeight * digit;
                // The capacity check also bounds the weight to at most 900,000 before doubling.
                runWeight *= 2;
                continue;
            }

            if (runLength > 0) {
                Charge(0, runLength);
                EnsureColumnCapacity(length + runLength, blockCapacity);
                byte front = _symbols[0];
                // Both count the run or neither does, so a refusal above can't take work back.
                _occurrences[front] += runLength;
                _chargedRuns += runLength;
                int end = length + runLength;
                while (length < end) {
                    if ((length & 4095) == 0) _token.ThrowIfCancellationRequested();
                    _column[length++] = front;
                }
                runLength = 0;
                runWeight = 1;
            }

            if (symbol == endOfBlock) {
                if (length == 0) throw Corrupt(tokenOffset, "a nonempty bzip2 block");
                return length;
            }

            if (length == blockCapacity) throw Corrupt(tokenOffset, "a literal within the declared block capacity");
            byte value = MoveToFront(_symbols, symbol - 1);
            EnsureColumnCapacity(length + 1, blockCapacity);
            _column[length++] = value;
            _occurrences[value]++;
        }
    }

    private int ReadSymbolMap() {
        long offset = _input.Offset;
        uint groups = _input.Read(16, "the group map");
        int count = 0;
        for (int group = 0; group < 16; group++) {
            if ((groups & (0x8000U >> group)) == 0) continue;
            uint map = _input.Read(16, "the byte map for a present group");
            for (int entry = 0; entry < 16; entry++) {
                if ((map & (0x8000U >> entry)) != 0) _symbols[count++] = (byte)(group * 16 + entry);
            }
        }
        if (count == 0) throw Corrupt(offset, "at least one byte in the bzip2 symbol map");
        return count;
    }

    private void ReadSelectors(int treeCount, int selectorCount) {
        if (_selectors.Length < selectorCount)
            _selectors = new byte[Math.Min(MaximumSelectors, Math.Max(selectorCount, _selectors.Length * 2))];

        // Reuse the leading length scratch space for the independent MTF list of tree IDs.
        for (int id = 0; id < treeCount; id++) _lengths[id] = (byte)id;
        for (int index = 0; index < selectorCount; index++) {
            long offset = _input.Offset;
            int rank = 0;
            while (_input.Read(1, "a terminating zero in the Huffman selector") != 0) {
                if (++rank == treeCount) throw Corrupt(offset, "a Huffman selector rank below the tree count");
            }
            _selectors[index] = MoveToFront(_lengths, rank);
        }
    }

    private void ReadTrees(int treeCount, int alphabetSize) {
        for (int id = 0; id < treeCount; id++) {
            long treeOffset = _input.Offset;
            Charge(0, alphabetSize + MaximumCodeLength);
            int width = (int)_input.Read(5, "the initial Huffman code length");
            CheckCodeLength(width, treeOffset);
            for (int symbol = 0; symbol < alphabetSize; symbol++) {
                while (_input.Read(1, "a Huffman length adjustment or terminator") != 0) {
                    long adjustmentOffset = _input.Offset;
                    width += _input.Read(1, "a Huffman length adjustment direction") == 0 ? 1 : -1;
                    CheckCodeLength(width, adjustmentOffset);
                }
                _lengths[symbol] = (byte)width;
            }
            (_trees[id] ??= new HuffmanTable()).Build(_lengths, alphabetSize, treeOffset);
        }
    }

    private static void CheckCodeLength(int length, long offset) {
        if (length < 1 || length > MaximumCodeLength)
            throw Corrupt(offset, "a Huffman code length between 1 and 20");
    }

    private static byte MoveToFront(byte[] values, int index) {
        byte value = values[index];
        if (index > 0) {
            Array.Copy(values, 0, values, 1, index);
            values[0] = value;
        }
        return value;
    }

    private void EnsureColumnCapacity(int required, int capacity) {
        if (required <= _column.Length) return;
        int newSize = Math.Min(capacity, Math.Max(required, Math.Max(256, _column.Length * 2)));
        Charge(0, newSize + _column.Length);
        Array.Resize(ref _column, newSize);
    }

    private void InvertBlock(int origin, int length) {
        // Counted column bytes, stable row permutation, and its traversal each scale with the BWT extent.
        Charge(0, 3L * length + _occurrences.Length);
        _columnUncharged = false;
        if (_next.Length < length) _next = new int[_column.Length];
        int first = 0;
        for (int symbol = 0; symbol < _occurrences.Length; symbol++) {
            int count = _occurrences[symbol];
            _occurrences[symbol] = first;
            first += count;
        }

        // Each entry holds the next row above its column byte (rows stay below 2^24), so the walk reads one entry per
        // output byte instead of the row and then the column.
        for (int row = 0; row < length; row++) {
            if ((row & 4095) == 0) _token.ThrowIfCancellationRequested();
            byte symbol = _column[row];
            _next[_occurrences[symbol]++] = row << 8 | symbol;
        }

        // A periodic column can revisit a rotation early. The length determines when to end the walk.
        int nextRow = origin, repeats = 0;
        byte previous = 0;
        for (int decoded = 0; decoded < length; decoded++) {
            if ((decoded & 4095) == 0) _token.ThrowIfCancellationRequested();
            int entry = _next[nextRow];
            nextRow = entry >> 8;
            byte value = (byte)entry;
            if (repeats == 4) {
                AppendRun(previous, value);
                repeats = 0;
            } else {
                AppendLiteral(value);
                repeats = value == previous ? repeats + 1 : 1;
                previous = value;
            }
        }
        if (repeats == 4) throw Corrupt(_input.Offset, "an RLE count byte after the four final equal literals");
    }

    private sealed class HuffmanTable {
        private readonly int[] _counts = new int[MaximumCodeLength + 1];
        private readonly int[] _firstCodes = new int[MaximumCodeLength + 1];
        private readonly int[] _firstIndices = new int[MaximumCodeLength + 1];
        private readonly int[] _writeIndices = new int[MaximumCodeLength + 1];
        private readonly int[] _orderedSymbols = new int[AlphabetCapacity];
        // Codes of at most FastBits bits, indexed by the next FastBits input bits: symbol << 5 | width, or 0.
        private readonly int[] _fast = new int[1 << FastBits];
        private int _minimumWidth;
        private int _maximumWidth;

        internal void Build(byte[] lengths, int alphabetSize, long offset) {
            Array.Clear(_counts, 0, _counts.Length);
            for (int symbol = 0; symbol < alphabetSize; symbol++) _counts[lengths[symbol]]++;

            _minimumWidth = 0;
            _maximumWidth = 0;
            int code = 0, index = 0;
            for (int width = 1; width <= MaximumCodeLength; width++) {
                code <<= 1;
                int count = _counts[width];
                if (code + count > (1 << width)) throw Corrupt(offset, "a prefix-free Huffman tree");
                _firstCodes[width] = code;
                _firstIndices[width] = index;
                _writeIndices[width] = index;
                if (count != 0) {
                    if (_minimumWidth == 0) _minimumWidth = width;
                    _maximumWidth = width;
                }
                code += count;
                index += count;
            }

            for (int symbol = 0; symbol < alphabetSize; symbol++)
                _orderedSymbols[_writeIndices[lengths[symbol]]++] = symbol;

            Array.Clear(_fast, 0, _fast.Length);
            for (int width = 1; width <= FastBits; width++) {
                for (int rank = 0; rank < _counts[width]; rank++) {
                    int first = (_firstCodes[width] + rank) << (FastBits - width);
                    int entry = _orderedSymbols[_firstIndices[width] + rank] << 5 | width;
                    for (int fill = 0; fill < 1 << (FastBits - width); fill++) _fast[first + fill] = entry;
                }
            }
        }

        internal int Read(BitInput input, long offset) {
            const string field = "a Huffman code assigned by the selected tree";
            if (input.TryPeek(FastBits, out int next)) {
                int entry = _fast[next];
                if (entry != 0) {
                    input.Skip(entry & 31);
                    return entry >> 5;
                }
            }
            int width = _minimumWidth;
            int code = (int)input.Read(width, field);
            while (true) {
                int relative = code - _firstCodes[width];
                if ((uint)relative < (uint)_counts[width])
                    return _orderedSymbols[_firstIndices[width] + relative];
                if (width == _maximumWidth) throw Corrupt(offset, field);
                code = (code << 1) | (int)input.Read(1, field);
                width++;
            }
        }
    }
}
