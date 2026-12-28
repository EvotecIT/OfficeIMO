using System.Buffers.Binary;
using System.Runtime.CompilerServices;
#if NET8_0_OR_GREATER
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Archives.Compression;

internal sealed partial class BZip2Decoder {
    private const int GroupSize = 50;
    private const int MaximumTrees = 6;
    private const int MaximumSelectors = (1 << 15) - 1;
    private const int MaximumCodeLength = 20;
    private const int FastBits = 10;
    private const int AlphabetCapacity = 258;

    /// <summary>Input that a whole group of tokens can't read past, with the word that its last code is read from.</summary>
    private const int GroupBytes = GroupSize * MaximumCodeLength / 8 + sizeof(ulong) + 1;
    /// <summary>How many bytes the move-to-front list has before and after its 256, so that it is moved in whole vectors.</summary>
    private const int SymbolMargin = 16;

    private byte[] _column = Array.Empty<byte>();
    // The column's own part of its buffer; a large one is followed by room for the walk that reuses it.
    private int _columnCapacity;
    private int[] _next = Array.Empty<int>();
    private byte[] _selectors = Array.Empty<byte>();
    // The values in move-to-front order, from SymbolMargin on.
    private readonly byte[] _symbols = new byte[256 + 2 * SymbolMargin];
    private readonly ushort[] _group = new ushort[GroupSize];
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

        var column = new ColumnState { RunWeight = 1 };
        int selectorIndex = 0, tokensLeft = 0;
        HuffmanTable? tree = null;

        while (true) {
            long tokenOffset = _input.Offset;
            if (tokensLeft == 0) {
                if (selectorIndex == selectorCount)
                    throw Corrupt(tokenOffset, "a Huffman selector for the next group of tokens");
                tree = _trees[_selectors[selectorIndex++]]!;
                tokensLeft = GroupSize;
            }
            if (_input.Buffered >= GroupBytes) {
                // This leaves the first token that is damaged, ends the block or needs a larger column to the code below.
                tokensLeft -= DecodeGroup(tree!, tokensLeft, ref column, blockCapacity, endOfBlock);
                if (tokensLeft == 0) continue;
                tokenOffset = _input.Offset;
            }
            tokensLeft--;

            int symbol = tree!.Read(_input, tokenOffset);
            if (symbol < 2) {
                // RUNA and RUNB are bijective base-two digits one and two, least significant digit first.
                int digit = symbol + 1;
                if (column.RunWeight > (blockCapacity - column.Length - column.RunLength) / digit)
                    throw Corrupt(tokenOffset, "a zero run within the declared block capacity");
                column.RunLength += column.RunWeight * digit;
                // The capacity check also bounds the weight to at most 900,000 before doubling.
                column.RunWeight *= 2;
                continue;
            }

            if (column.RunLength > 0) {
                int count = column.RunLength;
                Charge(0, count);
                EnsureColumnCapacity(column.Length + count, blockCapacity);
                byte front = _symbols[SymbolMargin];
                // Both count the run or neither does, so a refusal above can't take work back.
                _occurrences[front] += count;
                _chargedRuns += count;
                new Span<byte>(_column, column.Length, count).Fill(front);
                column.Length += count;
                column.RunLength = 0;
                column.RunWeight = 1;
            }

            if (symbol == endOfBlock) {
                if (column.Length == 0) throw Corrupt(tokenOffset, "a nonempty bzip2 block");
                return column.Length;
            }

            if (column.Length == blockCapacity) throw Corrupt(tokenOffset, "a literal within the declared block capacity");
            byte value = MoveToFront(_symbols, SymbolMargin, symbol - 1);
            EnsureColumnCapacity(column.Length + 1, blockCapacity);
            _column[column.Length++] = value;
            _occurrences[value]++;
        }
    }

    /// <summary>The column decoded so far and the zero run whose digits are being read.</summary>
    private struct ColumnState {
        internal int Length;
        internal int RunLength;
        internal int RunWeight;
    }

    /// <summary>Decodes the rest of a group of tokens, which lies inside the input buffer, up to the first one that is
    /// damaged, ends the block or needs a larger column. The input stops in front of that token.</summary>
    /// <returns>How many tokens were decoded.</returns>
    private int DecodeGroup(HuffmanTable tree, int count, ref ColumnState state, int blockCapacity, int endOfBlock) {
        ushort[] group = _group;
        long bit = _input.BufferedBit;
        int tokens = tree.ReadGroup(_input.Buffer, bit, group, count);
        int capacity = Math.Min(_columnCapacity, blockCapacity), length = state.Length, runLength = state.RunLength, runWeight = state.RunWeight;
        int runs = 0, token = 0;
        byte[] column = _column, symbols = _symbols;
        int[] occurrences = _occurrences;
        for (; token < tokens; token++) {
            int entry = group[token], symbol = entry >> 5;
            if (symbol < 2) {
                int digit = symbol + 1;
                if ((long)runWeight * digit > blockCapacity - length - runLength) break;
                runLength += runWeight * digit;
                runWeight *= 2;
            } else {
                if (symbol == endOfBlock || length + runLength >= capacity) break;
                if (runLength > 0) {
                    byte front = symbols[SymbolMargin];
                    occurrences[front] += runLength;
                    runs += runLength;
                    if (runLength <= 4 && length <= column.Length - 4) {
                        // Most runs are this short. What is written past the run is overwritten later.
                        Unsafe.WriteUnaligned(ref column[length], front * 0x01010101U);
                    } else {
                        new Span<byte>(column, length, runLength).Fill(front);
                    }
                    length += runLength;
                    runLength = 0;
                    runWeight = 1;
                }
                byte value = MoveToFront(symbols, SymbolMargin, symbol - 1);
                column[length++] = value;
                occurrences[value]++;
            }
            bit += entry & 31;
        }
        state.Length = length;
        state.RunLength = runLength;
        state.RunWeight = runWeight;
        _input.BufferedBit = bit;
        // The runs of a group are filled before they are charged, which a refusal still counts through the occurrences.
        if (runs > 0) {
            Charge(0, runs);
            _chargedRuns += runs;
        } else {
            _token.ThrowIfCancellationRequested();
        }
        return token;
    }

    private int ReadSymbolMap() {
        long offset = _input.Offset;
        uint groups = _input.Read(16, "the group map");
        int count = 0;
        for (int group = 0; group < 16; group++) {
            if ((groups & (0x8000U >> group)) == 0) continue;
            uint map = _input.Read(16, "the byte map for a present group");
            for (int entry = 0; entry < 16; entry++) {
                if ((map & (0x8000U >> entry)) != 0) _symbols[SymbolMargin + count++] = (byte)(group * 16 + entry);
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
            _selectors[index] = MoveToFront(_lengths, 0, rank);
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

    /// <summary>Moves the value at <paramref name="index"/> of the list that begins at <paramref name="start"/> to its front.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static byte MoveToFront(byte[] values, int start, int index) {
        byte value = values[start + index];
#if NET8_0_OR_GREATER
        if (Vector128.IsHardwareAccelerated && start >= SymbolMargin) {
            ref byte front = ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(values), start);
            for (; index >= Vector128<byte>.Count; index -= Vector128<byte>.Count) {
                ref byte last = ref Unsafe.Add(ref front, index - Vector128<byte>.Count);
                Unsafe.WriteUnaligned(ref Unsafe.Add(ref last, 1), Unsafe.ReadUnaligned<Vector128<byte>>(ref last));
            }
            // Shifts the first values up by one and keeps those after the index, without a branch on its size.
            Vector128<byte> kept = Unsafe.ReadUnaligned<Vector128<byte>>(ref front);
            Vector128<byte> moved = Unsafe.ReadUnaligned<Vector128<byte>>(ref Unsafe.Subtract(ref front, 1));
            Vector128<byte> positions = Vector128.Create((byte)0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15);
            Vector128<byte> shifted = Vector128.LessThanOrEqual(positions, Vector128.Create((byte)index));
            Unsafe.WriteUnaligned(ref front, Vector128.ConditionalSelect(shifted, moved, kept));
            front = value;
            return value;
        }
#endif
        if (index < 16) {
            for (int position = start + index; position > start; position--) values[position] = values[position - 1];
        } else {
            Buffer.BlockCopy(values, start, values, start + 1, index);
        }
        values[start] = value;
        return value;
    }

    private void EnsureColumnCapacity(int required, int capacity) {
        if (required <= _columnCapacity) return;
        int newSize = Math.Min(capacity, Math.Max(required, Math.Max(256, _columnCapacity * 2)));
        Charge(0, newSize + _columnCapacity);
        Array.Resize(ref _column, newSize < SegmentedLength ? newSize : newSize + ChunkSlack);
        _columnCapacity = newSize;
    }

    private void InvertBlock(int origin, int length) {
        // Counted column bytes, stable row permutation, and its traversal each scale with the BWT extent.
        Charge(0, 3L * length + _occurrences.Length);
        _columnUncharged = false;
        if (_next.Length <= length) _next = new int[_columnCapacity + 1];
        int first = 0;
        for (int symbol = 0; symbol < _occurrences.Length; symbol++) {
            int count = _occurrences[symbol];
            _occurrences[symbol] = first;
            first += count;
        }

        // Each entry holds the next row above its column byte (rows stay below 2^20), so the walk reads one entry per
        // output byte instead of the row and then the column.
        LinkRows(length);
        _repeats = 0;
        _previous = 0;
        ExpandRotation(origin, length);
        if (_repeats == 4) throw Corrupt(_input.Offset, "an RLE count byte after the four final equal literals");
    }

    private void LinkRows(int length) {
        // The occurrences are the column's own byte counts, so every byte's rows stay within its share of the table.
        ref byte column = ref _column[0];
        ref int next = ref _next[0];
        ref int rows = ref _occurrences[0];
        for (int start = 0; start < length; start += 4096) {
            _token.ThrowIfCancellationRequested();
            int end = Math.Min(length, start + 4096);
            for (int row = start; row < end; row++) {
                byte symbol = Unsafe.Add(ref column, row);
                ref int target = ref Unsafe.Add(ref rows, (int)symbol);
                Unsafe.Add(ref next, target++) = row << 8 | symbol;
            }
        }
    }

    /// <summary>Undoes the first run-length step: four equal bytes are followed by how many more there are.</summary>
    private void Expand(int offset, int count) {
        byte[] column = _column, output = _output;
        int end = offset + count, repeats = _repeats;
        byte previous = _previous;
        while (offset < end) {
            if (repeats == 4) {
                AppendRun(previous, column[offset++]);
                repeats = 0;
                continue;
            }
            CheckOutput(1);
            int position = _outputCount;
            int last = position + (int)Math.Min(Math.Min(end - offset, output.Length - position), _maximumOutput - _total - position);
            do {
                byte value = column[offset++];
                output[position++] = value;
                repeats = value == previous ? repeats + 1 : 1;
                previous = value;
            } while (position < last && repeats < 4);
            _outputCount = position;
            if (position == output.Length) FlushOutput();
        }
        _repeats = repeats;
        _previous = previous;
    }

    private sealed class HuffmanTable {
        private readonly int[] _counts = new int[MaximumCodeLength + 1];
        private readonly int[] _firstCodes = new int[MaximumCodeLength + 1];
        private readonly int[] _firstIndices = new int[MaximumCodeLength + 1];
        private readonly int[] _writeIndices = new int[MaximumCodeLength + 1];
        private readonly int[] _orderedSymbols = new int[AlphabetCapacity];
        // Codes of at most FastBits bits, indexed by the next FastBits input bits: symbol << 5 | width, or 0.
        private readonly ushort[] _fast = new ushort[1 << FastBits];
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
                    ushort entry = (ushort)(_orderedSymbols[_firstIndices[width] + rank] << 5 | width);
                    new Span<ushort>(_fast, first, 1 << (FastBits - width)).Fill(entry);
                }
            }
        }

        /// <summary>Reads the codes of a group, which the caller knows to lie inside <paramref name="input"/>, as
        /// symbol &lt;&lt; 5 | width. Stops at a code that the tree doesn't assign.</summary>
        /// <returns>How many codes were read.</returns>
        internal int ReadGroup(byte[] input, long bit, ushort[] group, int count) {
            const int codesPerWord = 5; // Each word has at least 57 bits left, and a short code takes at most FastBits.
            ushort[] fast = _fast;
            for (int token = 0; token < count;) {
                ulong word = WordAt(input, bit);
                for (int end = Math.Min(count, token + codesPerWord); token < end; token++) {
                    int entry = fast[(int)(word >> (64 - FastBits))];
                    if (entry == 0) {
                        entry = FindLongCode(WordAt(input, bit));
                        if (entry == 0) return token;
                        bit += entry & 31;
                        word = WordAt(input, bit);
                    } else {
                        bit += entry & 31;
                        word <<= entry & 31;
                    }
                    group[token] = (ushort)entry;
                }
            }
            return count;
        }

        private int FindLongCode(ulong word) {
            for (int width = FastBits + 1; width <= _maximumWidth; width++) {
                int relative = (int)(word >> (64 - width)) - _firstCodes[width];
                if ((uint)relative < (uint)_counts[width]) return _orderedSymbols[_firstIndices[width] + relative] << 5 | width;
            }
            return 0;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static ulong WordAt(byte[] input, long bit) =>
            BinaryPrimitives.ReadUInt64BigEndian(new ReadOnlySpan<byte>(input, (int)(bit >> 3), sizeof(ulong))) << (int)(bit & 7);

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
