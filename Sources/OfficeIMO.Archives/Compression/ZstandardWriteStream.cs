namespace OfficeIMO.Archives.Compression;

/// <summary>Writes one checksummed streaming frame, with block boundaries independent of the caller's write sizes.</summary>
/// <remarks>
/// Until the first block is complete the bytes wait in a small buffer, so a frame that is one short block sizes its
/// encoder to it. After that, writes go straight into the encoder's history. When the input is encoded in independent
/// parts, each part is a run of blocks that refers to nothing before it, and an empty raw block ends the frame.
/// </remarks>
internal sealed class ZstandardWriteStream : Stream, IAbortableWriteStream {
    private readonly Stream _destination;
    private readonly bool _leaveOpen;
    private readonly XxHash64 _checksum = new();
    private readonly ArchiveCompressionLevel _level;
    private readonly int _window;
    private readonly int _blockSize;
    private readonly byte[] _header = new byte[4];
    private readonly ArchivePartPipeline<PartEncoder>? _parts;
    // The first block, before the encoder exists.
    private byte[]? _first;
    private ZstandardBlockEncoder? _encoder;
    private int _count;
    private bool _faulted;
    private bool _disposed;

    internal ZstandardWriteStream(Stream destination, bool leaveOpen, ArchiveCompressionLevel level,
        ArchivePartEncoding parts = default, CancellationToken token = default) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        _destination = destination;
        _leaveOpen = leaveOpen;
        _level = ArchiveCompressionLevels.Validate(level);
        int windowLog = _level switch {
            ArchiveCompressionLevel.Fastest => 16,
            ArchiveCompressionLevel.Fast => 18,
            ArchiveCompressionLevel.Best => 22,
            ArchiveCompressionLevel.Smallest => 23,
            _ => 21
        };
        // No match in a part reaches back past its start, so the window can be no larger than a part; the encoder keeps
        // its matches inside the smaller window.
        while (parts.Enabled && windowLog > 16 && 1 << windowLog > parts.PartSize) windowLog--;
        _window = 1 << windowLog;
        _blockSize = Math.Min(_window, ZstandardBlockEncoder.MaximumBlockCapacity);
        if (parts.Enabled) {
            _parts = new ArchivePartPipeline<PartEncoder>(parts.PartSize, parts.MaxDegreeOfParallelism,
                () => new PartEncoder(new ZstandardBlockEncoder(_window, _blockSize, _level)), EncodePart, EmitPart, token);
        }
        // RFC 8878 frame header without a declared source length, with a content checksum.
        var header = new byte[] { 0x28, 0xB5, 0x2F, 0xFD, 0x04, (byte)((windowLog - 10) << 3) };
        _destination.Write(header, 0, header.Length);
    }

    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => !_disposed && !_faulted;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();

    public override void Flush() {
        EnsureWritable();
        try {
            _destination.Flush();
        } catch {
            _faulted = true;
            throw;
        }
    }

    public override void Write(byte[] buffer, int offset, int count) {
        EnsureWritable();
        ArgumentNullException.ThrowIfNull(buffer);
        ArgumentOutOfRangeException.ThrowIfNegative(offset);
        ArgumentOutOfRangeException.ThrowIfNegative(count);
        if (count > buffer.Length - offset) throw new ArgumentException("The offset and count exceed the source buffer.");
        try {
            if (_parts != null) {
                _parts.Write(buffer, offset, count);
                return;
            }
            while (count > 0) {
                ArraySegment<byte> target = Target();
                int take = Math.Min(count, _blockSize - _count);
                Buffer.BlockCopy(buffer, offset, target.Array!, target.Offset + _count, take);
                _count += take;
                offset += take;
                count -= take;
                if (_count == _blockSize) EmitBlock(final: false);
            }
        } catch {
            _faulted = true;
            throw;
        }
    }

    /// <summary>Reads <paramref name="source"/> to its end straight into the block buffer.</summary>
    internal void WriteFrom(Stream source, CancellationToken cancellationToken) {
        EnsureWritable();
        try {
            if (_parts != null) {
                _parts.WriteFrom(source);
                return;
            }
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                ArraySegment<byte> target = Target();
                int read = source.Read(target.Array!, target.Offset + _count, _blockSize - _count);
                // A cancellation requested during the read stops before the block it filled is written.
                cancellationToken.ThrowIfCancellationRequested();
                if (read == 0) return;
                _count += read;
                if (_count == _blockSize) EmitBlock(final: false);
            }
        } catch {
            _faulted = true;
            throw;
        }
    }

    public void Abort() {
        _faulted = true;
        _parts?.Dispose();
    }

    protected override void Dispose(bool disposing) {
        if (!disposing || _disposed) return;
        _disposed = true;
        try {
            if (!_faulted) {
                if (_parts != null) {
                    _parts.Finish();
                    WriteBlockHeader(0, 0, final: true);
                } else {
                    EmitBlock(final: true);
                }
                StoreHeader(_header, unchecked((uint)_checksum.Complete()));
                _destination.Write(_header, 0, 4);
            }
        } finally {
            _parts?.Dispose();
            if (!_leaveOpen) _destination.Dispose();
            base.Dispose(disposing);
        }
    }

    /// <summary>Encodes one part as blocks that never refer to an earlier part; none of them ends the frame.</summary>
    private long EncodePart(PartEncoder part, byte[] input, int count, MemoryStream output, CancellationToken token) {
        ZstandardBlockEncoder encoder = part.Encoder;
        encoder.StartIndependentPart();
        for (int offset = 0; offset < count;) {
            token.ThrowIfCancellationRequested();
            int length = Math.Min(_blockSize, count - offset);
            ArraySegment<byte> target = encoder.Input;
            Buffer.BlockCopy(input, offset, target.Array!, target.Offset, length);
            bool uniform = length > 1 && IsUniform(target.Array!, target.Offset, length);
            int encoded = length >= 4 ? encoder.Encode(length, uniform) : 0;
            if (uniform) {
                WriteBlockHeader(output, 1, length, final: false);
                output.WriteByte(input[offset]);
            } else if (encoded > 0) {
                WriteBlockHeader(output, 2, encoded, final: false);
                output.Write(encoder.Payload, 0, encoded);
            } else {
                WriteBlockHeader(output, 0, length, final: false);
                output.Write(input, offset, length);
            }
            offset += length;
        }
        return 0;
    }

    private void EmitPart(MemoryStream output, byte[] input, int count, long result) {
        _checksum.Append(input, 0, count);
        _destination.Write(output.GetBuffer(), 0, (int)output.Length);
    }

    private ArraySegment<byte> Target() {
        if (_encoder != null) return _encoder.Input;
        _first ??= new byte[_blockSize];
        return new ArraySegment<byte>(_first);
    }

    private void EmitBlock(bool final) {
        ArraySegment<byte> block = Target();
        byte[] data = block.Array!;
        int start = block.Offset;
        _checksum.Append(data, start, _count);
        bool uniform = _count > 1 && IsUniform(data, start, _count);
        int encoded = 0;
        if (_count >= 4 && !(uniform && final)) {
            if (_encoder == null) {
                int capacity = _blockSize;
                if (final) {
                    capacity = 4;
                    while (capacity < _count) capacity <<= 1;
                }
                _encoder = new ZstandardBlockEncoder(_window, capacity, _level);
                ArraySegment<byte> input = _encoder.Input;
                Buffer.BlockCopy(data, start, input.Array!, input.Offset, _count);
                _first = null;
                data = input.Array!;
                start = input.Offset;
            }
            encoded = _encoder.Encode(_count, uniform);
        }
        if (uniform) {
            WriteBlockHeader(1, _count, final);
            _destination.Write(data, start, 1);
        } else if (encoded > 0) {
            WriteBlockHeader(2, encoded, final);
            _destination.Write(_encoder!.Payload, 0, encoded);
        } else {
            WriteBlockHeader(0, _count, final);
            _destination.Write(data, start, _count);
        }
        _count = 0;
    }

    /// <summary>Whether every byte equals the first, compared as overlapping runs so the check is vectorized.</summary>
    private static bool IsUniform(byte[] data, int start, int count) {
        // Most blocks differ at the ends or the middle, which settles it without reading the block.
        byte first = data[start];
        if (data[start + count - 1] != first || data[start + count / 2] != first) return false;
        return data.AsSpan(start, count - 1).SequenceEqual(data.AsSpan(start + 1, count - 1));
    }

    private void WriteBlockHeader(int type, int count, bool final) {
        StoreHeader(_header, (uint)((count << 3) | (type << 1) | (final ? 1 : 0)));
        _destination.Write(_header, 0, 3);
    }

    private static void WriteBlockHeader(MemoryStream output, int type, int count, bool final) {
        uint word = (uint)((count << 3) | (type << 1) | (final ? 1 : 0));
        output.WriteByte((byte)word);
        output.WriteByte((byte)(word >> 8));
        output.WriteByte((byte)(word >> 16));
    }

    private static void StoreHeader(byte[] header, uint word) {
        header[0] = (byte)word;
        header[1] = (byte)(word >> 8);
        header[2] = (byte)(word >> 16);
        header[3] = (byte)(word >> 24);
    }

    private void EnsureWritable() {
        if (_disposed) throw new ObjectDisposedException(nameof(ZstandardWriteStream));
        if (_faulted) throw new InvalidOperationException("A previous write failed; the Zstandard frame is incomplete.");
    }

    /// <summary>One thread's block encoder, restarted for each part.</summary>
    private sealed class PartEncoder : IDisposable {
        internal PartEncoder(ZstandardBlockEncoder encoder) => Encoder = encoder;

        internal ZstandardBlockEncoder Encoder { get; }

        public void Dispose() { }
    }
}
