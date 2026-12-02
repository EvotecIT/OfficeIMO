using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.RarLegacy;

/// <summary>Decodes a fresh version-29 Huffman block whose body can emit only literals and one terminator.</summary>
internal sealed class Rar29LiteralDecoder {
    private const int PrecodeLengthCount = 20;
    private const int LengthCount = 404;
    private const int Terminal = 256;
    internal const int MaximumPrefixBytes = (9050 + 7) / 8;
    // Account for an examined prefix and the bounded construction of both Huffman alphabets.
    internal const int TableWork = PrecodeLengthCount + LengthCount;
    private readonly HuffmanTable _table;

    private Rar29LiteralDecoder(HuffmanTable table, int prefixBits) {
        _table = table;
        PrefixBits = prefixBits;
    }

    internal int PrefixBits { get; }

    internal static Rar29LiteralDecoder ReadPrefix(Stream source, CancellationToken token) {
        var bits = new PackedBits(source, token);
        if (bits.Read(2) != 0)
            throw new UnsupportedProfileException("Legacy RAR version 29 requires a fresh general-mode literal table.");
        var precode = new byte[PrecodeLengthCount];
        for (int index = 0; index < precode.Length;) {
            int width = bits.Read(4);
            int zeroRun = width == 15 ? bits.Read(4) : 0;
            if (zeroRun == 0) precode[index++] = (byte)width;
            else index = CheckRun(index, zeroRun + 2, precode.Length);
        }

        var lengths = new byte[LengthCount];
        var lengthsTable = new HuffmanTable(precode, precode.Length);
        for (int index = 0; index < lengths.Length;) {
            token.ThrowIfCancellationRequested();
            int symbol = lengthsTable.Read(bits);
            if (symbol < 16) {
                lengths[index++] = (byte)symbol;
                continue;
            }
            bool repeat = symbol is 16 or 17;
            if (repeat && index == 0) throw Invalid("A legacy RAR Huffman length repeat has no previous length.");
            int count = symbol is 16 or 18 ? bits.Read(3) + 3 : bits.Read(7) + 11;
            int end = CheckRun(index, count, lengths.Length);
            if (repeat) {
                byte previous = lengths[index - 1];
                while (index < end) lengths[index++] = previous;
            } else {
                index = end;
            }
        }

        for (int i = Terminal + 1; i < lengths.Length; i++) {
            if (lengths[i] != 0)
                throw new UnsupportedProfileException("The legacy RAR version-29 member declares nonliteral codes.");
        }
        if (lengths[Terminal] == 0) throw Invalid("The legacy RAR literal alphabet has no terminal symbol.");
        return new Rar29LiteralDecoder(new HuffmanTable(lengths, Terminal + 1), checked((int)bits.Position));
    }

    /// <summary>Copies and verifies one member. The input starts at the byte containing its first body bit.</summary>
    internal void CopyVerified(Stream source, long length, uint expectedCrc, Stream privateOutput, CancellationToken token) {
        var bits = new PackedBits(source, token);
        bits.Read(PrefixBits % 8);
        uint crc = OfficePngCrc32.Begin();
        var buffer = new byte[(int)Math.Min(65536, length)];
        while (length > 0) {
            token.ThrowIfCancellationRequested();
            int count = (int)Math.Min(buffer.Length, length);
            for (int i = 0; i < count; i++) {
                int symbol = _table.Read(bits);
                if (symbol == Terminal) throw Invalid("The legacy RAR literal block ended before its declared decoded size.");
                buffer[i] = (byte)symbol;
            }
            crc = OfficePngCrc32.Append(crc, buffer, 0, count);
            privateOutput.Write(buffer, 0, count);
            length -= count;
        }

        if (_table.Read(bits) != Terminal) throw Invalid("The legacy RAR literal block exceeds its declared decoded size.");
        if (bits.Read(2) != 1)
            throw new UnsupportedProfileException("The legacy RAR literal block uses an unsupported terminal control.");
        int pad = (int)((8 - bits.Position % 8) % 8);
        if (bits.Read(pad) != 0 || bits.Position / 8 != source.Length)
            throw Invalid("The legacy RAR literal block has nonzero padding or extra packed bytes.");
        if (OfficePngCrc32.Complete(crc) != expectedCrc) throw Invalid("The legacy RAR member checksum does not match.");
        token.ThrowIfCancellationRequested();
    }

    private static int CheckRun(int index, int count, int limit) {
        if (count > limit - index) throw Invalid("A legacy RAR Huffman length run exceeds its alphabet.");
        return index + count;
    }

    private static InvalidDataException Invalid(string message) => new(message);

    internal sealed class UnsupportedProfileException : NotSupportedException {
        internal UnsupportedProfileException(string message) : base(message) { }
    }

    private sealed class PackedBits(Stream source, CancellationToken token) {
        private readonly byte[] _buffer = new byte[(int)Math.Min(8192, source.Length)];
        private int _next;
        private int _end;
        private uint _reservoir;
        private int _available;

        internal long Position { get; private set; }

        internal int Read(int count) {
            while (_available < count) {
                if (_next == _end) {
                    token.ThrowIfCancellationRequested();
                    _end = source.Read(_buffer, 0, _buffer.Length);
                    if (_end == 0) throw Invalid("The legacy RAR literal block is truncated.");
                    _next = 0;
                }
                _reservoir = (_reservoir << 8) | _buffer[_next++];
                _available += 8;
            }
            _available -= count;
            Position += count;
            return (int)(_reservoir >> _available) & ((1 << count) - 1);
        }
    }

    private sealed class HuffmanTable {
        private const int MaximumWidth = 15;
        private readonly int[] _counts = new int[MaximumWidth + 1];
        private readonly int[] _firstCodes = new int[MaximumWidth + 1];
        private readonly int[] _firstIndexes = new int[MaximumWidth + 1];
        private readonly ushort[] _symbols;

        internal HuffmanTable(byte[] lengths, int count) {
            for (int symbol = 0; symbol < count; symbol++) {
                if (lengths[symbol] != 0) _counts[lengths[symbol]]++;
            }
            int code = 0, index = 0;
            for (int width = 1; width <= MaximumWidth; width++) {
                code = (code + _counts[width - 1]) << 1;
                _firstCodes[width] = code;
                _firstIndexes[width] = index;
                index += _counts[width];
                if (code + _counts[width] > (1 << width))
                    throw Invalid("A legacy RAR literal-profile Huffman alphabet is oversubscribed.");
            }
            if (index == 0) throw Invalid("A legacy RAR literal-profile Huffman alphabet is empty.");
            if (code + _counts[MaximumWidth] != (1 << MaximumWidth))
                throw new UnsupportedProfileException("The legacy RAR member uses an incomplete Huffman alphabet.");

            _symbols = new ushort[index];
            var next = (int[])_firstIndexes.Clone();
            for (int symbol = 0; symbol < count; symbol++) {
                int length = lengths[symbol];
                if (length != 0) _symbols[next[length]++] = (ushort)symbol;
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
