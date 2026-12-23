namespace OfficeIMO.Archives;

/// <summary>Seekable memory in pages, so growing never copies what is already held. Content of up to one page starts smaller
/// and doubles; content past the first <see cref="SmallPages"/> pages goes into larger ones, so that most ranges of it lie in
/// one page. <see cref="SetLength"/> keeps the pages, which the next content then fills.</summary>
internal sealed class ArchivePagedMemory : Stream {
    private const int SmallPageBytes = 64 * 1024;
    private const int SmallPages = 16;
    private const int LargePageBytes = SmallPageBytes * SmallPages;
    private const int FirstPageBytes = 1024;
    private readonly List<byte[]> _pages = new();
    private long _length;
    private long _position;
    private bool _disposed;

    public override bool CanRead => !_disposed;
    public override bool CanSeek => !_disposed;
    public override bool CanWrite => !_disposed;
    public override long Length => _length;
    public override long Position {
        get => _position;
        set => _position = value >= 0 ? value : throw new ArgumentOutOfRangeException(nameof(value));
    }
    public override void Flush() { }

    public override int Read(byte[] buffer, int offset, int count) {
        ThrowIfDisposed();
        int total = (int)Math.Min(count, _length - _position);
        if (total <= 0) return 0;
        for (int left = total; left > 0;) {
            int page = Locate(_position, out int start, out int size);
            int take = Math.Min(left, size - start);
            Buffer.BlockCopy(_pages[page], start, buffer, offset, take);
            _position += take;
            offset += take;
            left -= take;
        }
        return total;
    }

    public override void Write(byte[] buffer, int offset, int count) {
        ThrowIfDisposed();
        // The pages can hold earlier content, so a gap left by seeking past the end is cleared.
        if (count > 0 && _position > _length) SetLength(_position);
        while (count > 0) {
            int page = Locate(_position, out int start, out int size);
            int take = Math.Min(count, size - start);
            Buffer.BlockCopy(buffer, offset, Page(page, size, start + take), start, take);
            _position += take;
            offset += take;
            count -= take;
            if (_position > _length) _length = _position;
        }
    }

    public override void SetLength(long value) {
        while (_length < value) {
            int page = Locate(_length, out int start, out int size);
            int take = (int)Math.Min(value - _length, size - start);
            Array.Clear(Page(page, size, start + take), start, take);
            _length += take;
        }
        _length = value;
        if (_position > value) _position = value;
    }

    public override long Seek(long offset, SeekOrigin origin) => Position = origin switch {
        SeekOrigin.Begin => offset,
        SeekOrigin.Current => _position + offset,
        _ => _length + offset
    };

    internal void WriteTo(Stream destination, CancellationToken token = default) {
        long written = 0;
        while (written < _length) {
            int page = Locate(written, out _, out int size);
            int count = (int)Math.Min(size, _length - written);
            token.ThrowIfCancellationRequested();
            destination.Write(_pages[page], 0, count);
            written += count;
        }
    }

    /// <summary>Returns a range that lies in one page, or false.</summary>
    internal bool TryGetRange(long offset, long count, out ArraySegment<byte> bytes) {
        bytes = default;
        if (offset < 0 || count <= 0 || offset > _length - count) return false;
        int page = Locate(offset, out int start, out int size);
        if (count > size - start) return false;
        bytes = new ArraySegment<byte>(_pages[page], start, (int)count);
        return true;
    }

    protected override void Dispose(bool disposing) {
        _disposed = true;
        _pages.Clear();
        _length = _position = 0;
        base.Dispose(disposing);
    }

    private void ThrowIfDisposed() {
        if (_disposed) throw new ObjectDisposedException(nameof(ArchivePagedMemory));
    }

    /// <summary>The page that holds a position, with the position's offset in it and its complete size.</summary>
    private static int Locate(long position, out int start, out int size) {
        if (position < LargePageBytes) {
            size = SmallPageBytes;
            start = (int)position & (SmallPageBytes - 1);
            return (int)position / SmallPageBytes;
        }
        size = LargePageBytes;
        start = (int)(position & (LargePageBytes - 1));
        return SmallPages - 1 + (int)(position / LargePageBytes);
    }

    /// <summary>The page at an index, holding at least <paramref name="needed"/> bytes. Pages fill in order, so every page
    /// before the last one is complete.</summary>
    private byte[] Page(int index, int complete, int needed) {
        if (index == _pages.Count) {
            int size = complete;
            if (index == 0) {
                size = FirstPageBytes;
                while (size < needed) size *= 2;
            }
            _pages.Add(ArchiveBuffers.Allocate(size));
        } else if (_pages[index].Length < needed) {
            byte[] page = _pages[index];
            Array.Resize(ref page, Math.Min(complete, Math.Max(needed, page.Length * 2)));
            _pages[index] = page;
        }
        return _pages[index];
    }
}
