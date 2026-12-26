namespace OfficeIMO.Archives.RarLegacy;

internal sealed partial class Rar29Decoder {
    private const int PrecodeLengthCount = 20;
    private const int MainCount = 299;
    private const int DistanceCount = 60;
    private const int LowDistanceCount = 17;
    private const int RecentLengthCount = 28;
    private const int LengthCount = MainCount + DistanceCount + LowDistanceCount + RecentLengthCount;
    internal const int MaximumPrefixBytes = (9050 + 7) / 8;
    // Account for building the fixed size precode and expanded alphabets for each accepted table.
    internal const int TableWork = PrecodeLengthCount + LengthCount;
    // Reserve workspace for the retained lengths, four symbol arrays and canonical indexes, and their owner objects.
    internal const int CachedTableMetadataBytes = 3072;

    /// <summary>Reads an LZ table after the bit that tells it from a PPMd header. Without an earlier table, only the first block of
    /// a member or solid group is refused for asking to keep it; after PPMd blocks the lengths count from zero.</summary>
    private static Tables ReadTables(PackedBits bits, Tables? previous, bool first, CancellationToken token) {
        bool keepsLengths = bits.Read(1) != 0;
        if (keepsLengths && first)
            throw new UnsupportedProfileException("A standalone legacy RAR version-29 member needs a fresh first table.");
        byte[]? baseline = keepsLengths ? previous?.Lengths : null;

        var precode = new byte[PrecodeLengthCount];
        for (int index = 0; index < precode.Length;) {
            int width = bits.Read(4);
            int zeroRun = width == 15 ? bits.Read(4) : 0;
            if (zeroRun == 0) precode[index++] = (byte)width;
            else index = CheckRun(index, zeroRun + 2, precode.Length);
        }

        var lengths = new byte[LengthCount];
        var lengthsTable = new HuffmanTable(precode, 0, precode.Length);
        for (int index = 0; index < lengths.Length;) {
            token.ThrowIfCancellationRequested();
            int symbol = lengthsTable.Read(bits);
            if (symbol < 16) {
                lengths[index] = (byte)((symbol + (baseline?[index] ?? 0)) & 15);
                index++;
                continue;
            }
            bool repeat = symbol is 16 or 17;
            if (repeat && index == 0) throw Invalid("A legacy RAR Huffman length repeat has no previous length.");
            int count = symbol is 16 or 18 ? bits.Read(3) + 3 : bits.Read(7) + 11;
            int end = CheckRun(index, count, lengths.Length);
            if (repeat) {
                byte priorLength = lengths[index - 1];
                while (index < end) lengths[index++] = priorLength;
            } else {
                index = end;
            }
        }

        if (lengths[Terminal] == 0) throw Invalid("The legacy RAR main alphabet has no terminal symbol.");
        return new Tables(lengths, new HuffmanTable(lengths, 0, MainCount),
            BuildOptional(lengths, MainCount, DistanceCount),
            BuildOptional(lengths, MainCount + DistanceCount, LowDistanceCount),
            BuildOptional(lengths, MainCount + DistanceCount + LowDistanceCount, RecentLengthCount));
    }

    private static HuffmanTable? BuildOptional(byte[] lengths, int start, int count) {
        for (int i = start; i < start + count; i++) {
            if (lengths[i] != 0) return new HuffmanTable(lengths, start, count);
        }
        return null;
    }

    private static int CheckRun(int index, int count, int limit) {
        if (count > limit - index) throw Invalid("A legacy RAR Huffman length run exceeds its alphabet.");
        return index + count;
    }

    private sealed record Tables(byte[] Lengths, HuffmanTable Main, HuffmanTable? Distance, HuffmanTable? LowDistance,
        HuffmanTable? RecentLength);

    internal sealed class PackedBits(Stream source, CancellationToken token) {
        private readonly byte[] _buffer = new byte[(int)Math.Min(8192, source.Length)];
        private int _next;
        private int _end;
        private uint _reservoir;
        private int _available;

        internal long Position { get; private set; }
        internal int AlignmentBits => (int)((8 - Position % 8) % 8);

        internal int Read(int count) {
            if (_available < count) Fill(count);
            Skip(count);
            return (int)(_reservoir >> _available) & ((1 << count) - 1);
        }

        internal int NextByte() => Read(8);

        /// <summary>Returns the next bits without consuming them, with zero bits after the end of the data.</summary>
        internal int Peek(int count) {
            if (_available < count) Fill(count);
            int value = _available >= count ? (int)(_reservoir >> (_available - count)) : (int)(_reservoir << (count - _available));
            return value & ((1 << count) - 1);
        }

        internal void Skip(int count) {
            if (count > _available) throw Invalid("The legacy RAR block is truncated.");
            _available -= count;
            Position += count;
        }

        private void Fill(int count) {
            while (_available < count) {
                if (_next == _end) {
                    token.ThrowIfCancellationRequested();
                    _end = source.Read(_buffer, 0, _buffer.Length);
                    _next = 0;
                    if (_end == 0) return;
                }
                _reservoir = (_reservoir << 8) | _buffer[_next++];
                _available += 8;
            }
        }
    }

    /// <summary>Resolves short main codes with one lookup. It is built for a decode and not kept with the cached tables.</summary>
    private readonly struct HuffmanLookup {
        private const int LookupBits = 9;
        private readonly HuffmanTable _table;
        private readonly ushort[] _entries = new ushort[1 << LookupBits];

        internal HuffmanLookup(HuffmanTable table) {
            _table = table;
            table.FillLookup(_entries, LookupBits);
        }

        internal int Read(PackedBits bits) {
            int entry = _entries[bits.Peek(LookupBits)];
            if (entry == 0) return _table.Read(bits);
            bits.Skip(entry & 15);
            return entry >> 4;
        }
    }

    private sealed class HuffmanTable {
        private const int MaximumWidth = 15;
        private readonly int[] _counts = new int[MaximumWidth + 1];
        private readonly int[] _firstCodes = new int[MaximumWidth + 1];
        private readonly int[] _firstIndexes = new int[MaximumWidth + 1];
        private readonly ushort[] _symbols;

        internal HuffmanTable(byte[] lengths, int start, int count) {
            for (int symbol = 0; symbol < count; symbol++) {
                int length = lengths[start + symbol];
                if (length != 0) _counts[length]++;
            }
            int code = 0, index = 0;
            for (int width = 1; width <= MaximumWidth; width++) {
                code = (code + _counts[width - 1]) << 1;
                _firstCodes[width] = code;
                _firstIndexes[width] = index;
                index += _counts[width];
                if (code + _counts[width] > (1 << width))
                    throw Invalid("A legacy RAR Huffman alphabet is oversubscribed.");
            }
            if (index == 0) throw Invalid("A legacy RAR Huffman alphabet is empty.");
            if (code + _counts[MaximumWidth] != (1 << MaximumWidth))
                throw new UnsupportedProfileException("The legacy RAR member uses an incomplete Huffman alphabet.");

            _symbols = new ushort[index];
            var next = (int[])_firstIndexes.Clone();
            for (int symbol = 0; symbol < count; symbol++) {
                int length = lengths[start + symbol];
                if (length != 0) _symbols[next[length]++] = (ushort)symbol;
            }
        }

        /// <summary>Fills each lookup entry with a symbol and its width. Zero marks a longer code.</summary>
        internal void FillLookup(ushort[] entries, int lookupBits) {
            for (int width = 1; width <= lookupBits; width++) {
                int span = 1 << (lookupBits - width), next = _firstCodes[width] * span;
                for (int i = 0; i < _counts[width]; i++, next += span) {
                    var entry = (ushort)(_symbols[_firstIndexes[width] + i] << 4 | width);
                    for (int slot = next; slot < next + span; slot++) entries[slot] = entry;
                }
            }
        }

        internal int Read(PackedBits bits) {
            int code = 0;
            for (int width = 1; width <= MaximumWidth; width++) {
                code = (code << 1) | bits.Read(1);
                int offset = code - _firstCodes[width];
                if ((uint)offset < (uint)_counts[width]) return _symbols[_firstIndexes[width] + offset];
            }
            throw Invalid("A legacy RAR Huffman code has no assigned symbol.");
        }
    }
}
