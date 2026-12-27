namespace OfficeIMO.Archives.Compression;

/// <summary>Writes one LZ4 frame with predetermined block boundaries and checksums.</summary>
internal sealed class Lz4FrameWriteStream : CompressionWriteStream {
    private readonly CancellationToken _token;
    private readonly Lz4BlockEncoder _encoder;
    private readonly XxHash32 _contentHash = new();
    private readonly byte[] _encoded;
    private readonly byte[] _field = new byte[4];
    private readonly int _blockSize;
    private int _buffered;

    internal Lz4FrameWriteStream(Stream destination, bool leaveOpen, ArchiveCompressionLevel level, CancellationToken token = default)
        : base("LZ4", destination, leaveOpen) {
        _token = token;
        (int maximum, int code, bool linked) = ArchiveCompressionLevels.Validate(level) switch {
            ArchiveCompressionLevel.Fastest => (64 * 1024, 4, false),
            ArchiveCompressionLevel.Fast => (256 * 1024, 5, false),
            ArchiveCompressionLevel.Best => (1024 * 1024, 6, true),
            ArchiveCompressionLevel.Smallest => (4 * 1024 * 1024, 7, true),
            _ => (256 * 1024, 5, true)
        };
        _encoded = new byte[maximum + maximum / 255 + 16];
        _encoder = new Lz4BlockEncoder(maximum, linked, level);
        _blockSize = maximum;
        // Version one, both checksums, and no declared content size.
        byte[] descriptor = { linked ? (byte)0x44 : (byte)0x64, (byte)(code << 4) };
        WriteField(Lz4FrameDecoder.Magic);
        Destination.Write(descriptor, 0, descriptor.Length);
        Destination.WriteByte((byte)(XxHash32.Compute(descriptor, 0, descriptor.Length) >> 8));
    }

    protected override void WriteCore(byte[] buffer, int offset, int count) {
        while (count > 0) {
            _token.ThrowIfCancellationRequested();
            ArraySegment<byte> input = _encoder.Input;
            int take = Math.Min(count, _blockSize - _buffered);
            Buffer.BlockCopy(buffer, offset, input.Array!, input.Offset + _buffered, take);
            _buffered += take;
            offset += take;
            count -= take;
            if (_buffered == _blockSize) WriteBlock();
        }
    }

    /// <summary>Reads <paramref name="source"/> through EOF straight into the block buffer, without a copy in between.</summary>
    internal void WriteFrom(Stream source) {
        EnsureWritable();
        try {
            while (true) {
                _token.ThrowIfCancellationRequested();
                ArraySegment<byte> input = _encoder.Input;
                int count = source.Read(input.Array!, input.Offset + _buffered, _blockSize - _buffered);
                if (count == 0) return;
                _buffered += count;
                if (_buffered == _blockSize) WriteBlock();
            }
        } catch {
            Abort();
            throw;
        }
    }

    /// <summary>Writes the final buffered block and checksum. A failed writer cannot complete a partial frame.</summary>
    protected override void FinishCore() {
        _token.ThrowIfCancellationRequested();
        if (_buffered > 0) WriteBlock();
        WriteField(0);
        WriteField(_contentHash.GetCurrentHash());
    }

    private void WriteBlock() {
        ArraySegment<byte> input = _encoder.Input;
        int encoded = _encoder.Encode(_buffered, _encoded, _token);
        bool compressed = encoded < _buffered;
        byte[] data = compressed ? _encoded : input.Array!;
        int start = compressed ? 0 : input.Offset;
        int count = compressed ? encoded : _buffered;
        _contentHash.Append(input.Array!, input.Offset, _buffered);
        WriteField((uint)count | (compressed ? 0U : 0x80000000U));
        Destination.Write(data, start, count);
        _encoder.Complete(_buffered);
        _buffered = 0;
    }

    private void WriteField(uint value) {
        ArchiveLittleEndian.Write32(_field, 0, value);
        Destination.Write(_field, 0, _field.Length);
    }
}
