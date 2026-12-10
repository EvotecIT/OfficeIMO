namespace OfficeIMO.Archives;

/// <summary>Reads a caller stream strictly forward. Moving the position forward skips bytes; moving it back is refused.
/// Consumed bytes are bounded by the input limit.</summary>
internal sealed class ArchiveForwardStream : Stream {
    private readonly Stream _source;
    private readonly long _limit;
    private readonly byte[] _prefix;
    private int _prefixOffset;
    private long _position;
    private readonly byte[] _skip = new byte[81920];
    private readonly ArchiveOperationBudget? _operation;

    /// <summary>Creates the stream. With <paramref name="operation"/>, the prefix and every byte read from the source are
    /// charged to that shared input allowance once; replayed bytes are not charged again.</summary>
    internal ArchiveForwardStream(Stream source, byte[] prefix, int prefixLength, long limit, ArchiveOperationBudget? operation = null) {
        _source = source; _limit = limit; _operation = operation;
        _prefix = prefixLength == prefix.Length ? prefix : prefix.AsSpan(0, prefixLength).ToArray();
        _operation?.AdmitInput(prefixLength);
    }

    public override bool CanRead => true;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => throw new NotSupportedException();
    public override long Position {
        get => _position;
        set {
            if (value < _position) throw new NotSupportedException("A forward-only archive stream cannot move back.");
            if (!TrySkipTo(value)) throw new ArchiveCorruptionException("The archive ends early.");
        }
    }

    /// <summary>Skips to <paramref name="target"/> and returns false when the input ends first.</summary>
    internal bool TrySkipTo(long target) {
        while (_position < target) {
            int read = Read(_skip, 0, (int)Math.Min(_skip.Length, target - _position));
            if (read == 0) return false;
        }
        return true;
    }

    /// <summary>Whether at least one more byte follows, without consuming it.</summary>
    internal bool HasMoreData() {
        if (_prefixOffset < _prefix.Length || _pendingOffset < _pending.Length) return true;
        var one = new byte[1];
        if (ReadSource(one, 0, 1) == 0) return false;
        // Keep the byte for the next read.
        Unread(one);
        return true;
    }

    private byte[] _pending = Array.Empty<byte>();
    private int _pendingOffset;

    private void Unread(byte[] bytes) {
        _pending = bytes; _pendingOffset = 0;
        _position -= bytes.Length;
    }

    public override int Read(byte[] buffer, int offset, int count) {
        if (count == 0) return 0;
        int read;
        if (_prefixOffset < _prefix.Length) {
            read = Math.Min(count, _prefix.Length - _prefixOffset);
            Buffer.BlockCopy(_prefix, _prefixOffset, buffer, offset, read);
            _prefixOffset += read;
            _position += read;
            return read;
        }
        if (_pendingOffset < _pending.Length) {
            read = Math.Min(count, _pending.Length - _pendingOffset);
            Buffer.BlockCopy(_pending, _pendingOffset, buffer, offset, read);
            _pendingOffset += read;
            _position += read;
            return read;
        }
        return ReadSource(buffer, offset, count);
    }

    private int ReadSource(byte[] buffer, int offset, int count) {
        long remaining = _limit - _position;
        // Read one byte past the limit so that exceeding it is detected rather than truncated.
        int request = remaining >= count ? count : (int)Math.Max(1, remaining + 1);
        if (_operation != null) request = (int)Math.Min(request, Math.Max(1, _operation.RemainingInputBytes + 1));
        int read = _source.Read(buffer, offset, request);
        _position += read;
        if (_position > _limit) throw ArchiveLimits.Exceeded(nameof(ArchiveReaderOptions.MaxInputBytes), _limit);
        _operation?.AdmitInput(read);
        return read;
    }

    /// <summary>A read-only view of <paramref name="length"/> bytes starting at <paramref name="offset"/>, which must not
    /// lie behind the current position. Reading it moves this stream forward.</summary>
    internal Stream OpenWindow(long offset, long length) => new Window(this, offset, length);

    private sealed class Window : Stream {
        private readonly ArchiveForwardStream _owner;
        private readonly long _offset, _length;
        private long _read;

        internal Window(ArchiveForwardStream owner, long offset, long length) {
            _owner = owner; _offset = offset; _length = length;
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => _length;
        public override long Position { get => _read; set => throw new NotSupportedException(); }

        public override int Read(byte[] buffer, int offset, int count) {
            if (count == 0 || _read == _length) return 0;
            long at = _offset + _read;
            if (_owner._position != at) {
                if (_owner._position > at) throw new InvalidOperationException("The archive has moved past this member.");
                if (!_owner.TrySkipTo(at)) throw new ArchiveCorruptionException("An archive member body is truncated.");
            }
            int read = _owner.Read(buffer, offset, (int)Math.Min(count, _length - _read));
            if (read == 0) throw new ArchiveCorruptionException("An archive member body is truncated.");
            _read += read;
            return read;
        }

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    public override void Flush() { }
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}
