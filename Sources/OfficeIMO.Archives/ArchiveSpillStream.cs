namespace OfficeIMO.Archives;

/// <summary>Seekable staging buffer that keeps small content in memory and moves to a private temporary file above 8 MiB.</summary>
internal sealed class ArchiveSpillStream : Stream {
    internal const int DefaultMemoryLimit = 8 * 1024 * 1024;
    private readonly int _memoryLimit;
    private Stream _inner = new ArchivePagedMemory();

    private readonly long _temporaryLimit;
    private readonly long _outputLimit;

    /// <param name="memoryLimit">The length above which content moves to a temporary file.</param>
    /// <param name="temporaryLimit">The largest temporary file.</param>
    /// <param name="outputLimit">The caller's MaxOutputBytes, for content that goes to the output unchanged.</param>
    internal ArchiveSpillStream(int memoryLimit = DefaultMemoryLimit, long temporaryLimit = long.MaxValue, long outputLimit = long.MaxValue) {
        _outputLimit = outputLimit;
        _memoryLimit = memoryLimit;
        _temporaryLimit = temporaryLimit;
    }

    /// <summary>Stages content that is already in one array, which must not change afterwards.</summary>
    internal ArchiveSpillStream(ArraySegment<byte> content) : this() =>
        _inner = new MemoryStream(content.Array!, content.Offset, content.Count, writable: false, publiclyVisible: true);

    /// <summary>The memory or temporary file that holds the content now.</summary>
    internal Stream Content => _inner;

    public override bool CanRead => true;
    public override bool CanSeek => true;
    public override bool CanWrite => _inner.CanWrite;
    public override long Length => _inner.Length;
    public override long Position { get => _inner.Position; set => _inner.Position = value; }
    public override void Flush() => _inner.Flush();
    public override int Read(byte[] buffer, int offset, int count) => _inner.Read(buffer, offset, count);
    public override long Seek(long offset, SeekOrigin origin) => _inner.Seek(offset, origin);
    public override void SetLength(long value) => _inner.SetLength(value);

    public override void Write(byte[] buffer, int offset, int count) {
        long extent = Math.Max(_inner.Length, _inner.Position + count);
        if (extent > _outputLimit) throw ArchiveOutputStream.TooLarge(_outputLimit);
        if (extent > _memoryLimit && extent > _temporaryLimit)
            throw ArchiveLimits.Exceeded(nameof(ArchiveReaderOptions.MaxTemporaryBytes), _temporaryLimit);
        if (_inner is ArchivePagedMemory memory && extent > _memoryLimit) {
            Stream file = ArchiveTemporaryFile.Create();
            try {
                long position = memory.Position;
                memory.WriteTo(file);
                file.Position = position;
            } catch { file.Dispose(); throw; }
            memory.Dispose(); _inner = file;
        }
        _inner.Write(buffer, offset, count);
    }

    internal void CopyTo(Stream destination, CancellationToken token) {
        if (_inner is ArchivePagedMemory memory) { memory.WriteTo(destination, token); return; }
        _inner.Position = 0;
        var buffer = new byte[81920];
        int read;
        while ((read = _inner.Read(buffer, 0, buffer.Length)) > 0) {
            token.ThrowIfCancellationRequested();
            destination.Write(buffer, 0, read);
        }
    }

    /// <summary>Empties the stream for the next content, keeping its memory but not a temporary file.</summary>
    internal void Reset() {
        if (_inner is ArchivePagedMemory) {
            _inner.Position = 0;
            _inner.SetLength(0);
        } else {
            _inner.Dispose();
            _inner = new ArchivePagedMemory();
        }
    }

    protected override void Dispose(bool disposing) {
        if (disposing) _inner.Dispose();
        base.Dispose(disposing);
    }
}
