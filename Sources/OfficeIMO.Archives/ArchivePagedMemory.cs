namespace OfficeIMO.Archives;

/// <summary>Seekable memory in fixed-size pages, so growing never copies what is already held. Content of up to one page
/// starts smaller and doubles. <see cref="SetLength"/> keeps the pages, which the next content then fills.</summary>
internal sealed class ArchivePagedMemory : Stream {
    private const int PageBytes = 64 * 1024;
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
            int start = (int)(_position % PageBytes);
            int take = Math.Min(left, PageBytes - start);
            Buffer.BlockCopy(_pages[(int)(_position / PageBytes)], start, buffer, offset, take);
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
            int start = (int)(_position % PageBytes);
            int take = Math.Min(count, PageBytes - start);
            Buffer.BlockCopy(buffer, offset, Page((int)(_position / PageBytes), start + take), start, take);
            _position += take;
            offset += take;
            count -= take;
            if (_position > _length) _length = _position;
        }
    }

    public override void SetLength(long value) {
        while (_length < value) {
            int start = (int)(_length % PageBytes);
            int take = (int)Math.Min(value - _length, PageBytes - start);
            Array.Clear(Page((int)(_length / PageBytes), start + take), start, take);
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
        foreach (byte[] page in _pages) {
            int count = (int)Math.Min(PageBytes, _length - written);
            if (count <= 0) return;
            token.ThrowIfCancellationRequested();
            destination.Write(page, 0, count);
            written += count;
        }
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

    /// <summary>The page at an index, holding at least <paramref name="needed"/> bytes. Pages fill in order, so every page
    /// before the last one is complete.</summary>
    private byte[] Page(int index, int needed) {
        if (index == _pages.Count) {
            int size = PageBytes;
            if (index == 0) {
                size = FirstPageBytes;
                while (size < needed) size *= 2;
            }
            _pages.Add(ArchiveBuffers.Allocate(size));
        } else if (_pages[index].Length < needed) {
            byte[] page = _pages[index];
            Array.Resize(ref page, Math.Min(PageBytes, Math.Max(needed, page.Length * 2)));
            _pages[index] = page;
        }
        return _pages[index];
    }
}
