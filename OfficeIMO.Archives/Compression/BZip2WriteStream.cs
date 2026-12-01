namespace OfficeIMO.Archives.Compression;

/// <summary>Writes one BZh1 member with fixed raw block boundaries and block and member checksums.</summary>
internal sealed class BZip2WriteStream : Stream {
    private static readonly byte[] Header = { 0x42, 0x5a, 0x68, 0x31 };
    private readonly Stream _destination;
    private readonly bool _leaveOpen;
    private readonly CancellationToken _token;
    private readonly BZip2BitEncoder _output;
    private readonly byte[] _input = new byte[BZip2BlockEncoder.RawBlockCapacity];
    private BZip2BlockEncoder? _encoder;
    private int _buffered;
    private uint _combinedCrc;
    private bool _finished;
    private bool _faulted;
    private bool _disposed;

    /// <summary>Conservative packed size for a member with a known ZIP32 input extent.</summary>
    internal static long MaximumEncodedSize(uint rawSize) {
        const int footerBits = 48 + 32;
        long fullBlocks = rawSize / BZip2BlockEncoder.RawBlockCapacity;
        int tail = (int)(rawSize % BZip2BlockEncoder.RawBlockCapacity);
        long bits = 8 * Header.Length + footerBits
            + fullBlocks * BZip2BlockEncoder.MaximumEncodedBits(BZip2BlockEncoder.RawBlockCapacity);
        if (tail != 0) bits += BZip2BlockEncoder.MaximumEncodedBits(tail);
        return (bits + 7) / 8;
    }

    internal BZip2WriteStream(Stream destination, bool leaveOpen, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        cancellationToken.ThrowIfCancellationRequested();

        _destination = destination;
        _leaveOpen = leaveOpen;
        _token = cancellationToken;
        _output = new BZip2BitEncoder(destination);
        _destination.Write(Header, 0, Header.Length);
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
        try {
            _token.ThrowIfCancellationRequested();
            _output.FlushBytes();
            _destination.Flush();
        } catch {
            Abort();
            throw;
        }
    }

    public override void Write(byte[] buffer, int offset, int count) {
        EnsureWritable();
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0) throw new ArgumentOutOfRangeException(nameof(offset));
        if (count < 0) throw new ArgumentOutOfRangeException(nameof(count));
        if (count > buffer.Length - offset) throw new ArgumentException("The offset and count exceed the source buffer.");

#if NET8_0_OR_GREATER
        WriteInput(buffer.AsSpan(offset, count));
#else
        try {
            _token.ThrowIfCancellationRequested();
            while (count != 0) {
                int take = Math.Min(count, _input.Length - _buffered);
                Buffer.BlockCopy(buffer, offset, _input, _buffered, take);
                _buffered += take;
                offset += take;
                count -= take;
                if (_buffered == _input.Length) WriteBlock();
            }
        } catch {
            Abort();
            throw;
        }
#endif
    }

#if NET8_0_OR_GREATER
    public override void Write(ReadOnlySpan<byte> buffer) {
        EnsureWritable();
        WriteInput(buffer);
    }

    private void WriteInput(ReadOnlySpan<byte> buffer) {
        try {
            _token.ThrowIfCancellationRequested();
            while (!buffer.IsEmpty) {
                int take = Math.Min(buffer.Length, _input.Length - _buffered);
                buffer.Slice(0, take).CopyTo(_input.AsSpan(_buffered));
                _buffered += take;
                buffer = buffer.Slice(take);
                if (_buffered == _input.Length) WriteBlock();
            }
        } catch {
            Abort();
            throw;
        }
    }
#endif

    /// <summary>Completes the member exactly once, including its combined CRC and final byte padding.</summary>
    internal void Finish() {
        if (_finished) return;
        EnsureWritable();
        try {
            _token.ThrowIfCancellationRequested();
            if (_buffered > 0) WriteBlock();
            _output.Write(0x177245, 24);
            _output.Write(0x385090, 24);
            _output.Write(_combinedCrc, 32);
            _output.Finish();
            _destination.Flush();
            _finished = true;
        } catch {
            Abort();
            throw;
        }
    }

    /// <summary>Prevents an incomplete source or destination from being finalized as a complete member.</summary>
    internal void Abort() => _faulted = true;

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
        _token.ThrowIfCancellationRequested();
        uint blockCrc = BZip2Crc.Complete(BZip2Crc.Append(BZip2Crc.Begin(), _input, 0, _buffered));
        (_encoder ??= new BZip2BlockEncoder()).WriteBlock(_input, _buffered, blockCrc, _output, _token);
        _output.FlushBytes();
        _token.ThrowIfCancellationRequested();
        _combinedCrc = BZip2Crc.Combine(_combinedCrc, blockCrc);
        _buffered = 0;
    }

    private void EnsureWritable() {
        if (_disposed) throw new ObjectDisposedException(nameof(BZip2WriteStream));
        if (_finished || _faulted) throw new InvalidOperationException("The bzip2 stream writer has finished or failed.");
    }
}
