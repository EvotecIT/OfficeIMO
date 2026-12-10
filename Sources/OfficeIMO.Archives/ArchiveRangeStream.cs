namespace OfficeIMO.Archives;

/// <summary>Shares one immutable snapshot between its reader and the member range streams the reader returned. Reads are
/// serialized with the reader's own, and the snapshot is disposed once the reader and every range stream released it.</summary>
internal sealed class ArchiveSnapshotLease {
    private readonly Stream _snapshot;
    private readonly object _gate;
    private int _references = 1;

    internal ArchiveSnapshotLease(Stream snapshot, object gate) {
        _snapshot = snapshot;
        _gate = gate;
    }

    internal long Length => _snapshot.Length;

    internal void Acquire() {
        lock (_gate) {
            if (_references == 0) throw new ObjectDisposedException(nameof(ArchiveReader));
            _references++;
        }
    }

    internal void Release() {
        lock (_gate) {
            if (_references == 0 || --_references > 0) return;
            _snapshot.Dispose();
        }
    }

    internal int ReadAt(long position, byte[] buffer, int offset, int count) {
        lock (_gate) {
            _snapshot.Position = position;
            return _snapshot.Read(buffer, offset, count);
        }
    }
}

/// <summary>A seekable, read-only view of a stored member: one or more byte ranges of the reader's snapshot, read in
/// place rather than copied, where a negative offset marks a range of zeros. It stays valid after the reader is disposed.</summary>
internal sealed class ArchiveRangeStream : Stream {
    private readonly ArchiveSnapshotLease _lease;
    private readonly (long Offset, long Length)[] _extents;
    // _starts[i] is the member position where extent i begins, so a read finds its extent by binary search.
    private readonly long[] _starts;
    private readonly long _length;
    private long _position;
    private bool _disposed;

    internal ArchiveRangeStream(ArchiveSnapshotLease lease, IReadOnlyList<(long Offset, long Length)> extents, long length) {
        long total = 0;
        foreach (var (offset, extentLength) in extents) {
            if (extentLength < 0 || offset >= 0 && (offset > lease.Length || extentLength > lease.Length - offset))
                throw new ArchiveCorruptionException("A stored member lies outside the archive.");
            total = checked(total + extentLength);
        }
        if (total != length) throw new ArchiveCorruptionException("A stored member's ranges differ from its declared length.");
        _extents = extents.ToArray();
        _starts = new long[_extents.Length];
        for (int i = 1; i < _extents.Length; i++) _starts[i] = _starts[i - 1] + _extents[i - 1].Length;
        _length = length;
        lease.Acquire();
        _lease = lease;
    }

    public override bool CanRead => !_disposed;
    public override bool CanSeek => !_disposed;
    public override bool CanWrite => false;
    public override long Length { get { ThrowIfDisposed(); return _length; } }
    public override long Position {
        get { ThrowIfDisposed(); return _position; }
        set => Seek(value, SeekOrigin.Begin);
    }

    public override int Read(byte[] buffer, int offset, int count) {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(count));
        if (count == 0 || _position >= _length) return 0;
        int index = Array.BinarySearch(_starts, _position);
        if (index < 0) index = ~index - 1;
        // Empty extents share a start with the next one; skip to the extent that holds this position.
        while (_position - _starts[index] >= _extents[index].Length) index++;
        var (start, extentLength) = _extents[index];
        long within = _position - _starts[index];
        int request = (int)Math.Min(count, extentLength - within);
        if (start < 0) {
            Array.Clear(buffer, offset, request);
            _position += request;
            return request;
        }
        int read = _lease.ReadAt(start + within, buffer, offset, request);
        if (read <= 0) throw new ArchiveCorruptionException("A stored member ends before its declared length.");
        _position += read;
        return read;
    }

    public override long Seek(long offset, SeekOrigin origin) {
        ThrowIfDisposed();
        long target = origin switch {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => checked(_position + offset),
            SeekOrigin.End => checked(_length + offset),
            _ => throw new ArgumentOutOfRangeException(nameof(origin))
        };
        if (target < 0) throw new IOException("A stored member cannot be positioned before its start.");
        _position = target;
        return target;
    }

    public override void Flush() { }
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    protected override void Dispose(bool disposing) {
        if (!_disposed) {
            _disposed = true;
            _lease.Release();
        }
        base.Dispose(disposing);
    }

    private void ThrowIfDisposed() {
        if (_disposed) throw new ObjectDisposedException(nameof(ArchiveRangeStream));
    }
}
