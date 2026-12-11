namespace OfficeIMO.Archives.Compression;

/// <summary>Writes one LZ4 frame with predetermined block boundaries and checksums.</summary>
internal sealed class Lz4FrameWriteStream : Stream, IAbortableWriteStream {
    private readonly Stream _destination;
    private readonly bool _leaveOpen;
    private readonly CancellationToken _token;
    private readonly Lz4BlockEncoder _encoder;
    private readonly XxHash32 _contentHash = new();
    private readonly byte[] _encoded;
    private readonly byte[] _field = new byte[4];
    private readonly int _blockSize;
    private int _buffered;
    private bool _finished;
    private bool _faulted;
    private bool _disposed;

    internal Lz4FrameWriteStream(Stream destination, bool leaveOpen, ArchiveCompressionLevel level, CancellationToken token = default) {
        _destination = destination;
        _leaveOpen = leaveOpen;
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
        _destination.Write(descriptor, 0, descriptor.Length);
        _destination.WriteByte((byte)(XxHash32.Compute(descriptor, 0, descriptor.Length) >> 8));
    }

    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => !_disposed && !_finished && !_faulted;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();

    public override void Flush() {
        EnsureWritable();
        // Preserve block boundaries regardless of the caller's write sizes and intermediate flushes.
        try { _destination.Flush(); }
        catch { Abort(); throw; }
    }

    public override void Write(byte[] buffer, int offset, int count) {
        EnsureWritable();
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(count));
        try {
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
        } catch {
            Abort();
            throw;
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
    internal void Finish() {
        if (_finished) return;
        EnsureWritable();
        try {
            _token.ThrowIfCancellationRequested();
            if (_buffered > 0) WriteBlock();
            WriteField(0);
            WriteField(_contentHash.GetCurrentHash());
            _destination.Flush();
            _finished = true;
        } catch {
            Abort();
            throw;
        }
    }

    /// <summary>Discards the pending block after a source or destination failure.</summary>
    public void Abort() => _faulted = true;

    protected override void Dispose(bool disposing) {
        if (disposing && !_disposed) {
            try {
                if (!_faulted) Finish();
            } finally {
                _disposed = true;
                if (!_leaveOpen) _destination.Dispose();
            }
        }
        base.Dispose(disposing);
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
        _destination.Write(data, start, count);
        _encoder.Complete(_buffered);
        _buffered = 0;
    }

    private void WriteField(uint value) {
        ArchiveLittleEndian.Write32(_field, 0, value);
        _destination.Write(_field, 0, _field.Length);
    }

    private void EnsureWritable() {
        if (_disposed) throw new ObjectDisposedException(nameof(Lz4FrameWriteStream));
        if (_finished || _faulted) throw new InvalidOperationException("The LZ4 frame writer has finished or failed.");
    }
}
