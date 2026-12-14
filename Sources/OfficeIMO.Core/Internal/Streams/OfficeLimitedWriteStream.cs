namespace OfficeIMO.Core.Internal;

/// <summary>Forwards writes to a destination and throws before the bytes written through it would exceed a limit.</summary>
/// <remarks>
/// Used by writers so <see cref="OfficeOutputOptions.MaxOutputBytes"/> stops the output while it is written. A seekable
/// wrapper over a seekable destination forwards seeking and bounds the furthest byte written, measured from the start.
/// </remarks>
internal sealed class OfficeLimitedWriteStream : Stream {
    private readonly Stream _inner;
    private readonly long _maximumBytes;
    private readonly bool _leaveOpen;
    private readonly bool _seekable;
    private long _writtenBytes;

    internal OfficeLimitedWriteStream(Stream inner, long maximumBytes, bool leaveOpen, bool seekable = false) {
        _inner = inner ?? throw new ArgumentNullException(nameof(inner));
        if (maximumBytes < 1) throw new ArgumentOutOfRangeException(nameof(maximumBytes));
        _maximumBytes = maximumBytes;
        _leaveOpen = leaveOpen;
        _seekable = seekable && inner.CanSeek;
    }

    /// <summary>The destination the writes are forwarded to.</summary>
    internal Stream Inner => _inner;

    public override bool CanRead => _seekable && _inner.CanRead;
    public override bool CanSeek => _seekable;
    public override bool CanWrite => true;
    public override long Length => _seekable ? _inner.Length : _writtenBytes;
    public override long Position {
        get => _seekable ? _inner.Position : _writtenBytes;
        set {
            if (!_seekable) throw new NotSupportedException();
            _inner.Position = value;
        }
    }
    public override void Flush() => _inner.Flush();
    public override Task FlushAsync(CancellationToken cancellationToken) => _inner.FlushAsync(cancellationToken);
    public override int Read(byte[] buffer, int offset, int count) =>
        _seekable ? _inner.Read(buffer, offset, count) : throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) =>
        _seekable ? _inner.Seek(offset, origin) : throw new NotSupportedException();

    public override void SetLength(long value) {
        if (!_seekable) throw new NotSupportedException();
        if (value > _maximumBytes) throw CreateLimitException();
        _inner.SetLength(value);
    }

    public override void Write(byte[] buffer, int offset, int count) {
        Reserve(count);
        _inner.Write(buffer, offset, count);
    }

    public override void WriteByte(byte value) {
        Reserve(1);
        _inner.WriteByte(value);
    }

    public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
        Reserve(count);
        return _inner.WriteAsync(buffer, offset, count, cancellationToken);
    }

    private void Reserve(long count) {
        long start = _seekable ? _inner.Position : _writtenBytes;
        if (start > _maximumBytes - count) throw CreateLimitException();
        _writtenBytes += count;
    }

    private OfficeLimitExceededException CreateLimitException() =>
        new(OfficeLimitOwners.Output, nameof(OfficeOutputOptions.MaxOutputBytes), _maximumBytes, null, "The output is larger than MaxOutputBytes (" +
            _maximumBytes.ToString(System.Globalization.CultureInfo.InvariantCulture) + ") allows.");

    protected override void Dispose(bool disposing) {
        if (disposing && !_leaveOpen) _inner.Dispose();
        base.Dispose(disposing);
    }
}
