namespace OfficeIMO.Archives;

/// <summary>Collects entries for the formats that need the whole member list before writing, then writes them at Complete.
/// File content is copied when it is added into one shared staging store, kept in memory up to 8 MiB in total and then
/// moved to a single private temporary file, so many added files never hold more than that in memory. An entry that
/// fails or is cancelled while it is added faults the writer, and disposal then releases resources without writing.</summary>
internal abstract class BufferedArchiveWriter : ArchiveWriter {
    private readonly List<ArchiveWriteEntry> _entries = new();
    private readonly ArchiveSpillStream _store = new();
    private readonly Stream _destination;
    private readonly bool _leaveOpen;
    private long _copiedBytes, _largestFile;
    private byte[] _copyBuffer = Array.Empty<byte>();
    private bool _faulted;

    private protected BufferedArchiveWriter(ArchiveFormat format, ArchiveWriterOptions? options, Stream destination, bool leaveOpen)
        : base(format, options) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        _destination = destination; _leaveOpen = leaveOpen;
    }

    /// <summary>Refuses an entry the format cannot hold. The writer stays usable, and the failing Add names the entry.</summary>
    private protected virtual void CheckMember(ArchiveWriteEntry entry) { }

    /// <summary>Refuses content the format cannot hold. Called while it is copied, so an oversized source stops before it
    /// fills temporary storage.</summary>
    /// <param name="length">The bytes of the entry, as far as they are known.</param>
    /// <param name="total">The bytes of all entries with it.</param>
    private protected virtual void CheckSizes(long length, long total) { }

    /// <summary>Writes the archive with every collected entry.</summary>
    private protected abstract void WriteEntries(Stream destination, IReadOnlyList<ArchiveWriteEntry> entries, CancellationToken token);

    /// <summary>Accepts an entry, copying file content now so the source can be released before Complete. A failed or
    /// cancelled copy faults the writer, so disposal does not publish an archive without that entry.</summary>
    private protected sealed override void AddCore(ArchiveWriteEntry entry, CancellationToken token) {
        CheckMember(entry);
        if (entry.Kind != ArchiveEntryKind.File) {
            Stage(token, () => entry);
            return;
        }
        if (entry.Content is { } bytes) {
            Stage(token, () => entry.WithContent(Copy(bytes, token)));
            return;
        }
        Stage(token, () => {
            using Stream content = entry.OpenContent();
            return entry.WithContent(Copy(entry.Path, content, token));
        });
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

    /// <summary>The most content that groups of up to <paramref name="limit"/> bytes can hold; a larger file is a group of its own.</summary>
    private protected long LargestGroup(long limit) => Math.Min(_copiedBytes, Math.Max(limit, _largestFile));

    private const int CopyBytes = 81920;

    private Func<Stream> Copy(byte[] content, CancellationToken token) {
        CheckSizes(content.LongLength, checked(_copiedBytes + content.LongLength));
        long start = _store.Seek(0, SeekOrigin.End);
        for (int offset = 0, count; offset < content.Length; offset += count) {
            token.ThrowIfCancellationRequested();
            count = Math.Min(CopyBytes, content.Length - offset);
            _store.Write(content, offset, count);
        }
        _copiedBytes += content.LongLength;
        return Staged(start, content.LongLength);
    }

    /// <summary>Copies content into the private store and returns a factory that reads it back.</summary>
    private Func<Stream> Copy(string path, Stream content, CancellationToken token) {
        if (content.CanSeek) {
            long remaining = content.Length - content.Position;
            if (remaining < 0) throw new IOException("An archive member starts beyond the end of its stream: " + path);
            CheckSizes(remaining, checked(_copiedBytes + remaining));
        }
        long start = _store.Seek(0, SeekOrigin.End);
        if (_copyBuffer.Length == 0) _copyBuffer = new byte[CopyBytes];
        byte[] buffer = _copyBuffer;
        int read;
        long length = 0;
        while ((read = content.Read(buffer, 0, buffer.Length)) > 0) {
            token.ThrowIfCancellationRequested();
            length += read;
            _copiedBytes += read;
            CheckSizes(length, _copiedBytes);
            _store.Write(buffer, 0, read);
        }
        token.ThrowIfCancellationRequested();
        return Staged(start, length);
    }

    private Func<Stream> Staged(long start, long length) {
        _largestFile = Math.Max(_largestFile, length);
        return () => new StagedReadStream(_store, start, length);
    }

    private protected sealed override bool CoreFaulted => _faulted;

    private protected sealed override void FinishCore(CancellationToken cancellationToken) {
        try {
            WriteEntries(_destination, _entries, cancellationToken);
            _destination.Flush();
        } catch {
            _faulted = true;
            throw;
        }
    }

    protected sealed override void Dispose(bool disposing) {
        if (!disposing) return;
        try {
            FinishOnDispose();
        } finally {
            _store.Dispose();
            if (!_leaveOpen) _destination.Dispose();
        }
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
