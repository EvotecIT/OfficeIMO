namespace OfficeIMO.Archives;

/// <summary>The shape shared by every archive writer: start one on a destination stream, add entries in order, then
/// call <see cref="Finish"/> or dispose the writer. Each writer also offers static <c>Create</c> and
/// <c>CreateFromDirectory</c> helpers that write a whole archive in one call.</summary>
public abstract class ArchiveWriter : IDisposable {
    private protected ArchiveWriter() { }

    /// <summary>Adds one described file or directory entry.</summary>
    public abstract void Add(ArchiveWriteEntry entry, CancellationToken cancellationToken = default);

    /// <summary>Adds one file member from memory.</summary>
    public abstract void AddFile(string path, byte[] content, DateTimeOffset? lastWriteTime = null);

    /// <summary>Adds one file member from the stream's current position to its end. The stream is left open.</summary>
    public abstract void AddFile(string path, Stream content, DateTimeOffset? lastWriteTime = null,
        CancellationToken cancellationToken = default);

    /// <summary>Adds an explicit directory member.</summary>
    public abstract void AddDirectory(string path, DateTimeOffset? lastWriteTime = null);

    /// <summary>Completes the archive. Dispose also finishes unless an entry failed.</summary>
    public abstract void Finish();

    /// <summary>Finishes the archive unless an entry failed, then releases the destination unless it was left open.</summary>
    public void Dispose() {
        Dispose(true);
        GC.SuppressFinalize(this);
    }

    /// <summary>Releases the writer's resources.</summary>
    protected abstract void Dispose(bool disposing);
}

/// <summary>Collects entries for writers that need the whole member list before writing, then writes them at Finish.
/// File content is copied when it is added into one shared staging store, kept in memory up to 8 MiB in total and then
/// moved to a single private temporary file, so many added files never hold more than that in memory. An entry that
/// fails or is cancelled while it is added faults the writer, and disposal then releases resources without writing.</summary>
internal sealed class ArchiveWriteBuffer {
    private readonly List<ArchiveWriteEntry> _entries = new();
    private readonly ArchiveSpillStream _store = new();
    private readonly Stream _destination;
    private readonly bool _leaveOpen;
    private readonly Action<Stream, IReadOnlyList<ArchiveWriteEntry>> _write;
    private readonly Action<long, long>? _checkSizes;
    private long _copiedBytes;
    private bool _finished, _faulted, _disposed;

    /// <param name="destination">The archive destination.</param>
    /// <param name="leaveOpen">Whether disposal leaves the destination open.</param>
    /// <param name="write">Writes the collected entries at Finish.</param>
    /// <param name="checkSizes">Receives the entry's copied length and the total copied so far after each block, and
    /// throws when the format cannot hold them, so an oversized source stops copying instead of filling temporary
    /// storage before Finish rejects it.</param>
    internal ArchiveWriteBuffer(Stream destination, bool leaveOpen, Action<Stream, IReadOnlyList<ArchiveWriteEntry>> write,
        Action<long, long>? checkSizes = null) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        _destination = destination; _leaveOpen = leaveOpen; _write = write; _checkSizes = checkSizes;
    }

    /// <summary>Accepts an entry, copying file content now so the source can be released before Finish. A failed or
    /// cancelled copy faults the writer, so disposal does not publish an archive without that entry.</summary>
    internal void Add(ArchiveWriteEntry entry, CancellationToken token) {
        ThrowIfUnavailable();
        ArgumentNullException.ThrowIfNull(entry);
        if (entry.IsDirectory) {
            Stage(token, () => entry);
            return;
        }
        Stage(token, () => {
            using Stream content = entry.OpenContent();
            return Copy(entry.Path, content, entry.LastWriteTime, entry.UnixExecuteBits, token);
        });
    }

    internal void AddFile(string path, Stream content, DateTimeOffset? lastWriteTime, CancellationToken token) {
        ThrowIfUnavailable();
        ArgumentNullException.ThrowIfNull(path);
        ArgumentNullException.ThrowIfNull(content);
        Stage(token, () => Copy(path, content, lastWriteTime, 0, token));
    }

    private void Stage(CancellationToken token, Func<ArchiveWriteEntry> stage) {
        try {
            token.ThrowIfCancellationRequested();
            _entries.Add(stage());
        } catch {
            _faulted = true;
            throw;
        }
    }

    private ArchiveWriteEntry Copy(string path, Stream content, DateTimeOffset? lastWriteTime, int unixExecuteBits,
        CancellationToken token) {
        if (_checkSizes != null && content.CanSeek) {
            long remaining = content.Length - content.Position;
            if (remaining < 0) throw new IOException("An archive member starts beyond the end of its stream: " + path);
            _checkSizes(remaining, checked(_copiedBytes + remaining));
        }
        long start = _store.Seek(0, SeekOrigin.End);
        var buffer = new byte[81920];
        int read;
        long length = 0;
        while ((read = content.Read(buffer, 0, buffer.Length)) > 0) {
            token.ThrowIfCancellationRequested();
            length += read;
            _copiedBytes += read;
            _checkSizes?.Invoke(length, _copiedBytes);
            _store.Write(buffer, 0, read);
        }
        token.ThrowIfCancellationRequested();
        return ArchiveWriteEntry.File(path, () => new StagedReadStream(_store, start, length), lastWriteTime, unixExecuteBits);
    }

    internal void Finish() {
        if (_finished) return;
        ThrowIfUnavailable();
        try {
            _write(_destination, _entries);
            _destination.Flush();
            _finished = true;
        } catch {
            _faulted = true;
            throw;
        }
    }

    internal void Dispose() {
        if (_disposed) return;
        try {
            if (!_faulted) Finish();
        } finally {
            _disposed = true;
            _store.Dispose();
            if (!_leaveOpen) _destination.Dispose();
        }
    }

    private void ThrowIfUnavailable() {
        if (_disposed) throw new ObjectDisposedException(nameof(ArchiveWriter));
        if (_finished) throw new InvalidOperationException("The archive is already finished.");
        if (_faulted) throw new InvalidOperationException("The archive cannot continue after a failed write.");
    }

    /// <summary>Reads one entry's range of the shared store, positioning the store before every read so entries can be
    /// read in any order.</summary>
    private sealed class StagedReadStream : Stream {
        private readonly Stream _store;
        private readonly long _start;
        private readonly long _length;
        private long _position;
        internal StagedReadStream(Stream store, long start, long length) { _store = store; _start = start; _length = length; }
        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _length;
        public override long Position {
            get => _position;
            set => _position = value >= 0 ? value : throw new ArgumentOutOfRangeException(nameof(value));
        }
        public override int Read(byte[] buffer, int offset, int count) {
            long remaining = _length - _position;
            if (remaining <= 0 || count == 0) return 0;
            _store.Position = _start + _position;
            int read = _store.Read(buffer, offset, (int)Math.Min(count, remaining));
            _position += read;
            return read;
        }
        public override long Seek(long offset, SeekOrigin origin) => Position = origin switch {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => _position + offset,
            _ => _length + offset
        };
        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
