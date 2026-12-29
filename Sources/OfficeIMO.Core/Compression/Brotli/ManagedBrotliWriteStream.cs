namespace OfficeIMO.Compression;

/// <summary>Forward-only writer with fixed meta-block boundaries independent of caller writes and flushes.</summary>
internal sealed class ManagedBrotliWriteStream : Stream {
    private readonly Stream _destination;
    private readonly ManagedBrotliEncoder _encoder;
    private readonly ManagedBrotliBitWriter _bits;
    private readonly bool _leaveOpen;
    private readonly CancellationToken _token;
    private int _length;
    private bool _disposed, _failed;

    internal ManagedBrotliWriteStream(Stream destination, ManagedBrotliLevel level, bool leaveOpen, CancellationToken token = default) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("The Brotli destination must be writable.", nameof(destination));
        _encoder = new ManagedBrotliEncoder(level);
        _destination = destination;
        _bits = new ManagedBrotliBitWriter(destination);
        _bits.Reserve(64);
        _leaveOpen = leaveOpen;
        _token = token;
        int window = _encoder.WindowBits;
        if (window == 16) _bits.Write(0, 1);
        else if (window == 17) _bits.Write(1, 7);
        else _bits.Write(((window - 17) << 1) | 1, 4);
    }

    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => !_disposed && !_failed;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }

    public override void Write(byte[] buffer, int offset, int count) {
        CheckWritable();
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(offset));
        try {
            while (count != 0) {
                _token.ThrowIfCancellationRequested();
                ArraySegment<byte> block = _encoder.Input;
                int take = Math.Min(count, block.Count - _length);
                Buffer.BlockCopy(buffer, offset, block.Array!, block.Offset + _length, take);
                _length += take;
                offset += take;
                count -= take;
                if (_length == block.Count) EmitBlock();
            }
        } catch {
            Abort();
            throw;
        }
    }

    private void EmitBlock() {
        _token.ThrowIfCancellationRequested();
        _encoder.WriteBlock(_bits, _length);
        _bits.Drain();
        _length = 0;
    }

    internal void Abort() => _failed = true;

    public override void Flush() {
        CheckWritable();
        try {
            _bits.Drain();
            _destination.Flush();
        } catch {
            Abort();
            throw;
        }
    }

    public override async Task FlushAsync(CancellationToken cancellationToken) {
        CheckWritable();
        try {
            cancellationToken.ThrowIfCancellationRequested();
            _bits.Drain();
            await _destination.FlushAsync(cancellationToken).ConfigureAwait(false);
        } catch {
            Abort();
            throw;
        }
    }

    protected override void Dispose(bool disposing) {
        if (disposing && !_disposed) {
            _disposed = true;
            try {
                if (!_failed) {
                    _token.ThrowIfCancellationRequested();
                    if (_length != 0) EmitBlock();
                    _bits.Reserve(64);
                    _bits.Write(3, 2); // ISLAST and ISLASTEMPTY
                    _bits.Align();
                    _bits.Drain();
                }
            } finally {
                if (!_leaveOpen) _destination.Dispose();
            }
        }
        base.Dispose(disposing);
    }

    private void CheckWritable() {
        if (_disposed) throw new ObjectDisposedException(nameof(ManagedBrotliWriteStream));
        if (_failed) throw new InvalidOperationException("The Brotli writer cannot resume after a failed write.");
    }

    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
}
