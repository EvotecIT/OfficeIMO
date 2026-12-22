using System.Buffers;

namespace OfficeIMO.Email.Store;

/// <summary>
/// A working file of the PST writer: journals, indexes and table rows that are read back or changed before the store is
/// complete. A bounded number of pages stays in memory and the rest goes to disk, so a small one never becomes a file
/// unless a checkpoint has to keep it.
/// </summary>
internal class PstWriterWorkingFile : Stream {
    internal const int JournalPageSize = 32 * 1024;
    private const int TemporaryPageSize = 8 * 1024;
    private const int MaximumPages = 16;
    private readonly int _pageSize;
    private readonly bool _temporary;
    private readonly List<Page> _pages = new List<Page>();
    private string _path;
    private Page? _current;
    private FileStream? _file;
    private long _fileLength;
    private long _length;
    private long _position;
    private long _clock;
    private bool _preserve;
    private bool _disposed;

    /// <summary>Creates a named working file, or opens the one a checkpoint kept.</summary>
    internal PstWriterWorkingFile(string path, bool resume = false) : this(path, JournalPageSize, temporary: false) {
        if (!resume) return;
        _file = Open(FileMode.Open);
        _fileLength = _length = _file.Length;
    }

    private PstWriterWorkingFile(string path, int pageSize, bool temporary) {
        _path = path;
        _pageSize = pageSize;
        _temporary = temporary;
    }

    /// <summary>Creates a short-lived working file. It gets a unique name if it has to go to disk.</summary>
    internal static PstWriterWorkingFile CreateTemporary(string pathPrefix) =>
        new PstWriterWorkingFile(pathPrefix, TemporaryPageSize, temporary: true);

    public override bool CanRead => !_disposed;
    public override bool CanSeek => !_disposed;
    public override bool CanWrite => !_disposed;
    public override long Length => _length;

    public override long Position {
        get => _position;
        set {
            ArgumentOutOfRangeException.ThrowIfNegative(value);
            _position = value;
        }
    }

    public override int Read(byte[] buffer, int offset, int count) {
        int total = (int)Math.Min(count, Math.Max(0, _length - _position));
        int remaining = total;
        while (remaining > 0) {
            Page page = GetPage(_position / _pageSize);
            int pageOffset = (int)(_position % _pageSize);
            int take = Math.Min(remaining, _pageSize - pageOffset);
            Buffer.BlockCopy(page.Bytes, pageOffset, buffer, offset, take);
            offset += take;
            remaining -= take;
            _position += take;
        }
        return total;
    }

    public override void Write(byte[] buffer, int offset, int count) {
        while (count > 0) {
            Page page = GetPage(_position / _pageSize);
            int pageOffset = (int)(_position % _pageSize);
            int take = Math.Min(count, _pageSize - pageOffset);
            Buffer.BlockCopy(buffer, offset, page.Bytes, pageOffset, take);
            page.IsDirty = true;
            offset += take;
            count -= take;
            _position += take;
            if (_position > _length) _length = _position;
        }
    }

    /// <summary>Fills <paramref name="record"/> from <paramref name="offset"/>.</summary>
    internal void ReadRecord(long offset, byte[] record) {
        _position = offset;
        if (Read(record, 0, record.Length) != record.Length) {
            throw new EndOfStreamException("A PST working file record is truncated.");
        }
    }

    internal void WriteRecord(long offset, byte[] record) {
        _position = offset;
        Write(record, 0, record.Length);
    }

    public override long Seek(long offset, SeekOrigin origin) => Position = checked(offset +
        (origin == SeekOrigin.Current ? _position : origin == SeekOrigin.End ? _length : 0));

    /// <summary>Changes the length. Bytes added later past a shortened end read as zero.</summary>
    public override void SetLength(long value) {
        ArgumentOutOfRangeException.ThrowIfNegative(value);
        if (value < _length) {
            for (int index = _pages.Count - 1; index >= 0; index--) {
                Page page = _pages[index];
                long start = page.Index * _pageSize;
                if (start >= value) Release(index);
                else if (value - start < _pageSize) {
                    int kept = (int)(value - start);
                    Array.Clear(page.Bytes, kept, _pageSize - kept);
                }
            }
            if (_file != null && _fileLength > value) {
                _file.SetLength(value);
                _fileLength = value;
            }
        }
        _length = value;
    }

    public override void Flush() => Flush(durable: false);

    /// <summary>Writes everything to the file, and to the disk itself when <paramref name="durable"/> is set.</summary>
    internal void Flush(bool durable) {
        _file ??= Open(FileMode.CreateNew);
        _pages.Sort((left, right) => left.Index.CompareTo(right.Index));
        foreach (Page page in _pages) WritePage(page);
        if (_fileLength < _length) {
            _file.SetLength(_length);
            _fileLength = _length;
        }
        if (durable) _file.Flush(flushToDisk: true);
    }

    /// <summary>Keeps the file, with its current content, when the writer is disposed.</summary>
    internal void PreserveOnDispose() => _preserve = true;

    protected override void Dispose(bool disposing) {
        if (disposing && !_disposed) {
            _disposed = true;
            try {
                if (_preserve) Flush(durable: false);
            } finally {
                while (_pages.Count > 0) Release(_pages.Count - 1);
                if (_file != null) {
                    _file.Dispose();
                    if (!_preserve) TryDelete(_path);
                }
            }
        }
        base.Dispose(disposing);
    }

    private Page GetPage(long index) {
        if (_current != null && _current.Index == index) return _current;
        Page? page = null;
        foreach (Page candidate in _pages) {
            if (candidate.Index == index) {
                page = candidate;
                break;
            }
        }
        page ??= LoadPage(index);
        page.LastUse = ++_clock;
        return _current = page;
    }

    private Page LoadPage(long index) {
        Page page;
        if (_pages.Count < MaximumPages) {
            page = new Page(ArrayPool<byte>.Shared.Rent(_pageSize));
            _pages.Add(page);
        } else {
            page = _pages[0];
            foreach (Page candidate in _pages) {
                if (candidate.LastUse < page.LastUse) page = candidate;
            }
            _file ??= Open(FileMode.CreateNew);
            WritePage(page);
        }
        // Until it is filled, the page answers for no part of the file.
        page.Index = -1;
        int loaded = 0;
        long start = index * _pageSize;
        if (start < _fileLength) {
            _file!.Position = start;
            int available = (int)Math.Min(_pageSize, _fileLength - start);
            while (loaded < available) {
                int read = _file.Read(page.Bytes, loaded, available - loaded);
                if (read == 0) throw new EndOfStreamException("A PST working file is truncated.");
                loaded += read;
            }
        }
        Array.Clear(page.Bytes, loaded, _pageSize - loaded);
        page.Index = index;
        return page;
    }

    private void WritePage(Page page) {
        if (!page.IsDirty) return;
        long start = page.Index * _pageSize;
        int count = (int)Math.Min(_pageSize, _length - start);
        _file!.Position = start;
        _file.Write(page.Bytes, 0, count);
        _fileLength = Math.Max(_fileLength, start + count);
        page.IsDirty = false;
    }

    private void Release(int index) {
        Page page = _pages[index];
        if (ReferenceEquals(page, _current)) _current = null;
        _pages.RemoveAt(index);
        ArrayPool<byte>.Shared.Return(page.Bytes);
    }

    private FileStream Open(FileMode mode) {
        if (_temporary) _path = string.Concat(_path, ".", Guid.NewGuid().ToString("N"));
        // The pages are the buffer.
        return new FileStream(_path, mode, FileAccess.ReadWrite, FileShare.Read, bufferSize: 1);
    }

    internal static void TryDelete(string path) {
        try { File.Delete(path); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }

    private sealed class Page {
        internal Page(byte[] bytes) { Bytes = bytes; }
        internal byte[] Bytes { get; }
        internal long Index { get; set; }
        internal long LastUse { get; set; }
        internal bool IsDirty { get; set; }
    }
}
