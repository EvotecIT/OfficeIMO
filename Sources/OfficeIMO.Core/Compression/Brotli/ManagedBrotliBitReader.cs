using System.Buffers.Binary;

namespace OfficeIMO.Compression;

internal sealed class ManagedBrotliFormatException : IOException {
    internal ManagedBrotliFormatException(long offset, string expected)
        : base($"Invalid Brotli data at byte {offset}: expected {expected}.") {
        Offset = offset;
        Expected = expected;
    }

    internal long Offset { get; }
    internal string Expected { get; }
}

/// <summary>Buffers input while keeping offsets relative to the first stream byte.</summary>
internal sealed class ManagedBrotliBitReader {
    private readonly Stream _source;
    private readonly byte[] _buffer = new byte[32768];
    private int _start, _end;
    private ulong _bits;
    private int _available;
    private long _loaded;
    internal CancellationToken? AsyncInputToken { get; set; }

    internal ManagedBrotliBitReader(Stream source) => _source = source;

    // The buffered bits and bytes, for a decoder that keeps them in locals until it gives them back to Resume.
    internal byte[] Buffer => _buffer;
    internal int Start => _start;
    internal int End => _end;
    internal ulong Bits => _bits;
    internal int Available => _available;

    /// <summary>Takes back the position. Bits above <paramref name="available"/> are dropped, because their byte is still unread.</summary>
    internal void Resume(ulong bits, int available, int position) {
        _bits = bits & ((1UL << available) - 1);
        _available = available;
        _loaded += position - _start;
        _start = position;
    }

    internal long Offset => _loaded - ((_available + 7) >> 3);
    internal long LastByteOffset => _loaded - (_available >> 3) - 1;

    internal ManagedBrotliFormatException Invalid(string expected) => new(Offset, expected);

    internal int Read(int count) {
        int value = Peek(count);
        Drop(count);
        return value;
    }

    // Prefix lookups may peek past the final byte. Drop checks the actual code length.
    internal int Peek(int count) {
        if (_available < count) Load(count);
        return (int)(_bits & ((1u << count) - 1));
    }

    private void Load(int count) {
        if (_end - _start >= sizeof(ulong)) {
            int bytes = (63 - _available) >> 3;
            _bits |= BinaryPrimitives.ReadUInt64LittleEndian(new ReadOnlySpan<byte>(_buffer, _start, sizeof(ulong))) << _available;
            _start += bytes;
            _available += bytes * 8;
            _loaded += bytes;
            // Aligned reads take the bytes that didn't fit from the buffer.
            _bits &= ulong.MaxValue >> (64 - _available);
            return;
        }
        while (_available < count && Refill()) {
            _bits |= (ulong)_buffer[_start++] << _available;
            _available += 8;
            _loaded++;
        }
    }

    internal void Drop(int count) {
        if (count > _available) throw new ManagedBrotliFormatException(_loaded, "more compressed input");
        _bits >>= count;
        _available -= count;
    }

    internal void Align() {
        int padding = _available & 7;
        long offset = Offset;
        if (Read(padding) != 0) throw new ManagedBrotliFormatException(offset, "zero alignment bits");
    }

    internal void RequireEnd() {
        Align();
        if (_available != 0 || Refill()) throw Invalid("end of stream");
    }

    // Aligned reads serve both the raw output path and metadata skipping.
    /// <summary>How many of <paramref name="count"/> bytes the next <see cref="ReadAligned"/> returns, so they can be charged first.</summary>
    internal int NextAligned(int count) {
        if (_available != 0) return 1;
        if (!Refill()) throw Invalid("more compressed input");
        return Math.Min(count, _end - _start);
    }

    internal int ReadAligned(byte[]? output, int offset, int count) {
        if (_available != 0) {
            if (output != null) output[offset] = (byte)_bits;
            Drop(8);
            return 1;
        }
        int take = NextAligned(count);
        if (output != null) System.Buffer.BlockCopy(_buffer, _start, output, offset, take);
        _start += take;
        _loaded += take;
        return take;
    }

    private bool Refill() {
        if (_start < _end) return true;
        _start = 0;
        _end = AsyncInputToken is { } token
            ? _source.ReadAsync(_buffer, 0, _buffer.Length, token).GetAwaiter().GetResult()
            : _source.Read(_buffer, 0, _buffer.Length);
        return _end != 0;
    }
}
