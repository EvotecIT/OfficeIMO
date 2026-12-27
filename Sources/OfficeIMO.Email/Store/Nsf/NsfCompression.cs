namespace OfficeIMO.Email.Store;

/// <summary>Decodes the compression used for NSF superblocks, bucket descriptor blocks, items and attachments.</summary>
internal static class NsfCompression {
    private const int FirstCxBit = 3;
    private const int CxEndLength = 0x102;
    private const int MaximumCxExpansion = 83;
    private const int MaximumCxRunBits = 16;
    private const int HuffmanEndOfBlock = 256;
    private const int MaximumHuffmanTableLength = 2 * HuffmanEndOfBlock * 2;
    private const int CopyBufferLength = 81920;
    private const int FlagLz1Compressed = 1;
    private const int FlagLz1Unchanged = 2;
    private const int FlagLz1Last = 4;
    private const int Lz1EndOfChunk = 0xFFF;
    // The next power of two after the longest distance, 1921 + 4094.
    private const int Lz1WindowLength = 8192;

    /// <summary>Decodes the length-prefixed segments of a structure to exactly its declared size.</summary>
    internal static byte[] DecodeCxSegments(byte[] source, int offset, int end, int expectedLength) {
        byte[] output = AllocateCxOutput(end - offset, expectedLength);
        int written = 0;
        while (written < expectedLength) {
            if (end - offset < 4) throw NsfSource.Invalid("A compressed structure ends early.");
            uint header = EmailBinary.ReadUInt32(source, offset);
            offset += 4;
            uint length = header & 0x7FFFFFFF;
            if (length == 0 || length > end - offset) throw NsfSource.Invalid("A compressed segment has an invalid size.");
            int count = (int)length;
            if ((header & 0x80000000) != 0) {
                if (count > expectedLength - written) throw NsfSource.Invalid("A structure is larger than declared.");
                Buffer.BlockCopy(source, offset, output, written, count);
                written += count;
            } else {
                written = DecodeCx(source, offset, count, output, written);
            }
            offset += count;
        }
        return output;
    }

    /// <summary>Decodes one CX stream to exactly its declared size.</summary>
    internal static byte[] DecodeCx(byte[] source, int offset, int count, int expectedLength) {
        byte[] output = AllocateCxOutput(count, expectedLength);
        if (DecodeCx(source, offset, count, output, 0) != expectedLength)
            throw NsfSource.Invalid("A compressed value does not have its declared size.");
        return output;
    }

    private static byte[] AllocateCxOutput(int sourceLength, int expectedLength) {
        if (sourceLength < 0 || expectedLength < 0 || expectedLength > (long)sourceLength * MaximumCxExpansion)
            throw NsfSource.Invalid("A compressed structure declares an impossible size.");
        return new byte[expectedLength];
    }

    private static int DecodeCx(byte[] source, int offset, int count, byte[] output, int written) {
        var bits = new LittleEndianBits(source, offset, count, FirstCxBit);
        while (true) {
            if (bits.Read(1) == 0) {
                if (written >= output.Length) throw NsfSource.Invalid("A structure is larger than declared.");
                output[written++] = (byte)bits.Read(8);
                continue;
            }
            int length = ReadCxRun(ref bits) + 2;
            if (length >= CxEndLength) return written;
            // A two-byte repetition always refers to the previous 255 bytes, so its upper distance bits are not stored.
            int distance = (length > 2 ? ReadCxRun(ref bits) << 8 : 0) | bits.Read(8);
            if (distance == 0 || distance > written || length > output.Length - written)
                throw NsfSource.Invalid("A compressed structure contains an invalid reference.");
            for (int index = 0; index < length; index++, written++) output[written] = output[written - distance];
        }
    }

    private static int ReadCxRun(ref LittleEndianBits bits) {
        int width = 0;
        while (bits.Read(1) == 0) {
            if (++width > MaximumCxRunBits) throw NsfSource.Invalid("A compressed structure contains an invalid length.");
        }
        return width == 0 ? 0 : (1 << width) - 1 + bits.Read(width);
    }

    /// <summary>Decodes a Huffman-compressed attachment and checks its size and stored byte sum.</summary>
    internal static void DecodeHuffman(NsfSource source, long offset, long length, Stream output, long expectedLength,
        CancellationToken cancellationToken) {
        var input = new ByteInput(source, offset, length, cancellationToken);
        uint expectedSum = input.ReadUInt32();
        uint sum = 0;
        long written = 0;
        var buffer = new byte[CopyBufferLength];
        int buffered = 0;
        while (written < expectedLength) {
            int tableLength = input.ReadUInt16();
            if (tableLength == 0 || tableLength > MaximumHuffmanTableLength || tableLength % 4 != 0)
                throw NsfSource.Invalid("A compressed attachment has an invalid code table.");
            var table = new short[tableLength / 2];
            for (int index = 0; index < table.Length; index++) table[index] = unchecked((short)input.ReadUInt16());

            int node = 0;
            int current = 0;
            int available = 0;
            while (true) {
                if (available == 0) {
                    current = input.ReadByte();
                    available = 8;
                }
                available--;
                int entry = table[2 * node + ((current >> available & 1) != 0 ? 0 : 1)];
                if (entry < 0) {
                    node = -entry;
                    if (2 * node >= table.Length) throw NsfSource.Invalid("A compressed attachment has an invalid code table.");
                    continue;
                }
                node = 0;
                if (entry == HuffmanEndOfBlock) break;
                if (entry > HuffmanEndOfBlock || written >= expectedLength)
                    throw NsfSource.Invalid("A compressed attachment is larger than declared.");
                buffer[buffered++] = (byte)entry;
                sum = unchecked(sum + (uint)entry);
                written++;
                if (buffered == buffer.Length) {
                    output.Write(buffer, 0, buffered);
                    buffered = 0;
                }
            }
        }
        output.Write(buffer, 0, buffered);
        if (sum != expectedSum) throw NsfSource.Invalid("A compressed attachment does not match its stored checksum.");
    }

    /// <summary>Decodes an attachment with LZ1 compression to exactly its declared size.</summary>
    /// <remarks>The data is a sequence of chunks that do not refer to each other. Each has its stored and original size.</remarks>
    internal static void DecodeLz1(NsfSource source, long offset, long length, Stream output, long expectedLength,
        CancellationToken cancellationToken) {
        var input = new ByteInput(source, offset, length, cancellationToken);
        var window = new Lz1Window(output);
        int flags;
        do {
            uint stored = input.ReadUInt32();
            uint original = input.ReadUInt32();
            flags = input.ReadUInt16();
            int kind = flags & (FlagLz1Compressed | FlagLz1Unchanged);
            if (stored > input.Remaining || original > expectedLength - window.Written ||
                kind != FlagLz1Compressed && (kind != FlagLz1Unchanged || stored != original))
                throw NsfSource.Invalid("A compressed attachment has an invalid chunk.");
            if (kind == FlagLz1Unchanged) {
                for (uint index = 0; index < stored; index++) window.Write(input.ReadByte());
            } else {
                DecodeLz1Chunk(new BigEndianBits(input, stored), window, original);
            }
        } while ((flags & FlagLz1Last) == 0);
        window.Flush();
        if (window.Written != expectedLength) throw NsfSource.Invalid("A compressed attachment does not have its declared size.");
    }

    private static void DecodeLz1Chunk(BigEndianBits bits, Lz1Window window, uint length) {
        long start = window.Written;
        while (true) {
            int count = 1;
            int distance = 0;
            int value = 0;
            if (bits.Read(1) == 0) {
                value = bits.Read(8);
            } else {
                if (bits.Read(1) == 0) {
                    distance = 1 + bits.Read(7);
                } else {
                    int high = bits.Read(3);
                    if (high != 7) {
                        distance = 129 + (high << 8 | bits.Read(8));
                    } else {
                        int low = bits.Read(12);
                        if (low == Lz1EndOfChunk) break;
                        distance = 1921 + low;
                    }
                }
                int code = bits.Read(4);
                count = code < 8 ? 2 + code
                    : code < 12 ? 10 + 16 * (code - 8) + bits.Read(4)
                    : 74 + 256 * (code - 12) + bits.Read(8);
            }
            long written = window.Written - start;
            if (distance > written || count > length - written) throw NsfSource.Invalid("A compressed attachment contains an invalid reference.");
            if (distance == 0) window.Write(value);
            else window.Repeat(distance, count);
        }
        if (window.Written - start != length) throw NsfSource.Invalid("A compressed attachment has a chunk of the wrong size.");
        bits.SkipRemaining();
    }

    /// <summary>Keeps the last bytes that were written, which later codes repeat.</summary>
    private sealed class Lz1Window {
        private readonly Stream _output;
        private readonly byte[] _bytes = new byte[Lz1WindowLength];

        internal Lz1Window(Stream output) => _output = output;

        internal long Written { get; private set; }

        internal void Write(int value) {
            int position = (int)(Written++ % Lz1WindowLength);
            _bytes[position] = (byte)value;
            if (position == Lz1WindowLength - 1) _output.Write(_bytes, 0, Lz1WindowLength);
        }

        internal void Repeat(int distance, int count) {
            for (int index = 0; index < count; index++) Write(_bytes[(int)((Written - distance) % Lz1WindowLength)]);
        }

        internal void Flush() => _output.Write(_bytes, 0, (int)(Written % Lz1WindowLength));
    }

    /// <summary>Reads codes from the bytes of one chunk, most significant bit first.</summary>
    private sealed class BigEndianBits {
        private readonly ByteInput _input;
        private uint _remaining;
        private uint _buffer;
        private int _available;

        internal BigEndianBits(ByteInput input, uint length) {
            _input = input;
            _remaining = length;
        }

        internal int Read(int count) {
            while (_available < count) {
                if (_remaining-- == 0) throw NsfSource.Invalid("A compressed attachment ends early.");
                _buffer = _buffer << 8 | (uint)_input.ReadByte();
                _available += 8;
            }
            _available -= count;
            return (int)(_buffer >> _available & (1u << count) - 1);
        }

        internal void SkipRemaining() {
            for (; _remaining > 0; _remaining--) _input.ReadByte();
        }
    }

    private struct LittleEndianBits {
        private readonly byte[] _source;
        private readonly int _end;
        private int _next;
        private uint _buffer;
        private int _available;

        internal LittleEndianBits(byte[] source, int offset, int count, int skippedBits) {
            _source = source;
            _next = offset;
            _end = offset + count;
            _buffer = 0;
            _available = 0;
            Read(skippedBits);
        }

        internal int Read(int count) {
            while (_available < count) {
                if (_next >= _end) throw NsfSource.Invalid("A compressed structure ends early.");
                _buffer |= (uint)_source[_next++] << _available;
                _available += 8;
            }
            int value = (int)(_buffer & (1u << count) - 1);
            _buffer >>= count;
            _available -= count;
            return value;
        }
    }

    private sealed class ByteInput {
        private readonly NsfSource _source;
        private readonly CancellationToken _cancellationToken;
        private readonly byte[] _buffer = new byte[CopyBufferLength];
        private long _offset;
        private long _remaining;
        private int _position;
        private int _count;

        internal ByteInput(NsfSource source, long offset, long length, CancellationToken cancellationToken) {
            _source = source;
            _offset = offset;
            _remaining = length;
            _cancellationToken = cancellationToken;
        }

        internal long Remaining => _remaining + _count - _position;

        internal int ReadByte() {
            if (_position == _count) {
                _count = (int)Math.Min(_buffer.Length, _remaining);
                if (_count <= 0) throw NsfSource.Invalid("A compressed attachment ends early.");
                _source.Read(_offset, _buffer, _count, _cancellationToken);
                _offset += _count;
                _remaining -= _count;
                _position = 0;
            }
            return _buffer[_position++];
        }

        internal int ReadUInt16() => ReadByte() | ReadByte() << 8;
        internal uint ReadUInt32() => (uint)ReadUInt16() | (uint)ReadUInt16() << 16;
    }
}
