namespace OfficeIMO.Archives;

/// <summary>Reads a caller stream strictly forward. Moving the position forward skips bytes; moving it back is refused.
/// Consumed bytes are bounded by the input limit.</summary>
internal sealed class ArchiveForwardStream : Stream {
    private readonly Stream _source;
    private readonly long _limit;
    // Bytes already taken from the source that the next reads return first: the prefix, then whatever was put back.
    private byte[] _pending;
    private int _pendingOffset;
    private byte[]? _history;
    // Input taken early by ReadAhead. It follows the pending bytes.
    private ArchiveSpillStream? _ahead;
    private long _aheadOffset, _fetched;
    private long _position;
    private readonly byte[] _skip = new byte[81920];
    private readonly ArchiveOperationBudget? _operation;

    /// <summary>Creates the stream. With <paramref name="operation"/>, the prefix and every byte read from the source are
    /// charged to that shared input allowance once; replayed bytes are not charged again.</summary>
    internal ArchiveForwardStream(Stream source, byte[] prefix, int prefixLength, long limit, ArchiveOperationBudget? operation = null) {
        _source = source; _limit = limit; _operation = operation;
        _pending = prefixLength == prefix.Length ? prefix : prefix.AsSpan(0, prefixLength).ToArray();
        _fetched = prefixLength;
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
            if (!TrySkipTo(value)) throw ArchiveCorruption.Create("The archive ends early.");
        }
    }

    /// <summary>Skips to <paramref name="target"/> and returns false when the input ends first.</summary>
    internal bool TrySkipTo(long target, CancellationToken token = default) {
        while (_position < target) {
            token.ThrowIfCancellationRequested();
            int read = Read(_skip, 0, (int)Math.Min(_skip.Length, target - _position));
            if (read == 0) return false;
        }
        return true;
    }

    /// <summary>Whether at least one more byte follows, without consuming it.</summary>
    internal bool HasMoreData() {
        if (_pendingOffset < _pending.Length) return true;
        var one = new byte[1];
        if (ReadSource(one, 0, 1) == 0) return false;
        // Keep the byte for the next read.
        Unread(one, 0, 1);
        return true;
    }

    /// <summary>Puts back the bytes that were read last, so that the next read returns them again.</summary>
    internal void Unread(byte[] bytes, int offset, int count) {
        if (count == 0) return;
        int waiting = _pending.Length - _pendingOffset;
        var joined = new byte[count + waiting];
        Buffer.BlockCopy(bytes, offset, joined, 0, count);
        Buffer.BlockCopy(_pending, _pendingOffset, joined, count, waiting);
        _pending = joined; _pendingOffset = 0;
        _position -= count;
    }

    /// <summary>Keeps the last <paramref name="count"/> bytes read for <see cref="ReadHistory"/>. Call it before the first read.</summary>
    internal void KeepHistory(int count) => _history = new byte[count];

    /// <summary>The bytes just before the current position, as many as were kept.</summary>
    internal byte[] ReadHistory() {
        byte[] history = _history!;
        var result = new byte[(int)Math.Min(history.Length, _position)];
        for (int index = 0; index < result.Length; index++) result[index] = history[(_position - result.Length + index) % history.Length];
        return result;
    }

    // Every byte has its slot by position, so reading a byte again after it was put back changes nothing.
    private void Remember(byte[] buffer, int offset, int count) {
        if (_history is not { } history) return;
        int skipped = Math.Max(0, count - history.Length);
        offset += skipped; count -= skipped;
        int slot = (int)((_position + skipped) % history.Length), first = Math.Min(count, history.Length - slot);
        Buffer.BlockCopy(buffer, offset, history, slot, first);
        Buffer.BlockCopy(buffer, offset + first, history, 0, count - first);
    }

    public override int Read(byte[] buffer, int offset, int count) {
        if (count == 0) return 0;
        int read;
        if (_pendingOffset < _pending.Length) {
            read = Math.Min(count, _pending.Length - _pendingOffset);
            Buffer.BlockCopy(_pending, _pendingOffset, buffer, offset, read);
            Remember(buffer, offset, read);
            _pendingOffset += read;
            _position += read;
            return read;
        }
        return ReadSource(buffer, offset, count);
    }

    private int ReadSource(byte[] buffer, int offset, int count) {
        int read;
        if (_ahead is { } ahead && _aheadOffset < ahead.Length) {
            ahead.Position = _aheadOffset;
            read = ahead.Read(buffer, offset, count);
            _aheadOffset += read;
        } else read = Fetch(buffer, offset, count);
        Remember(buffer, offset, read);
        _position += read;
        return read;
    }

    /// <summary>How much more input the limits allow.</summary>
    internal long AllowedInput => Math.Min(_limit - _fetched, _operation?.RemainingInputBytes ?? long.MaxValue);

    /// <summary>Takes up to <paramref name="count"/> more bytes from the source and keeps them for later reads. Returns false when
    /// the input has ended.</summary>
    internal bool ReadAhead(long count, CancellationToken token) {
        _ahead ??= new ArchiveSpillStream();
        if (_aheadOffset == _ahead.Length) {
            _ahead.Reset();
            _aheadOffset = 0;
        }
        while (count > 0) {
            token.ThrowIfCancellationRequested();
            int read = Fetch(_skip, 0, (int)Math.Min(_skip.Length, count));
            if (read == 0) return false;
            _ahead.Position = _ahead.Length;
            _ahead.Write(_skip, 0, read);
            count -= read;
        }
        return true;
    }

    // Every byte is charged when it leaves the source, however often it is read afterwards.
    private int Fetch(byte[] buffer, int offset, int count) {
        long remaining = _limit - _fetched;
        // Read one byte past the limit so that exceeding it is detected rather than truncated.
        int request = remaining >= count ? count : (int)Math.Max(1, remaining + 1);
        if (_operation != null) request = (int)Math.Min(request, Math.Max(1, _operation.RemainingInputBytes + 1));
        int read = _source.Read(buffer, offset, request);
        _fetched += read;
        if (_fetched > _limit) throw ArchiveLimits.Exceeded(nameof(ArchiveReaderOptions.MaxInputBytes), _limit);
        _operation?.AdmitInput(read);
        return read;
    }

    /// <summary>Releases what was read ahead. The source stays open.</summary>
    protected override void Dispose(bool disposing) {
        if (disposing) _ahead?.Dispose();
        base.Dispose(disposing);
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
                if (!_owner.TrySkipTo(at)) throw ArchiveCorruption.Create("An archive member body is truncated.");
            }
            int read = _owner.Read(buffer, offset, (int)Math.Min(count, _length - _read));
            if (read == 0) throw ArchiveCorruption.Create("An archive member body is truncated.");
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
