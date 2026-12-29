using System.Buffers;
namespace OfficeIMO.Pdf;

/// <summary>Bounded page-content storage that spills completed page streams to a temporary file.</summary>
internal sealed class PdfPageContentStore : IDisposable {
    internal const long DefaultMemoryLimitBytes = 4L * 1024L * 1024L;

    private readonly List<Entry> _entries = new List<Entry>();
    private Task? _compressionTail;
    private readonly long _memoryLimitBytes;
    private long _memoryBytes;
    private long _peakMemoryBytes;
    private FileStream? _spillStream;
    // Appends track the spill length themselves: moving the position flushes the stream's write buffer, so it moves
    // back to the end only after a read moved it away.
    private long _spillLength;
    private bool _spillAtEnd = true;
    private string? _spillPath;
    private bool _disposed;

    internal PdfPageContentStore(long memoryLimitBytes = DefaultMemoryLimitBytes) {
#pragma warning disable CA1512 // Cross-target guard supports netstandard2.0 and net472.
        ArgumentOutOfRangeException.ThrowIfLessThan(memoryLimitBytes, 0L);
#pragma warning restore CA1512
        _memoryLimitBytes = memoryLimitBytes;
    }

    internal bool IsSpilled => _spillStream != null;
    internal string? SpillPath => _spillPath;
    internal long RetainedMemoryBytes => _memoryBytes;
    internal long PeakRetainedMemoryBytes => _peakMemoryBytes;

    internal PdfPageContentHandle Store(string content) =>
        StoreBytes(PdfEncoding.Latin1GetBytes(content ?? string.Empty));

    // Overload that encodes the builder directly to bytes, skipping a per-page content string.
    // The page is encoded and compacted in a pooled buffer, so only the bytes that stay in memory are allocated.
    internal PdfPageContentHandle Store(System.Text.StringBuilder content) {
        Guard.NotNull(content, nameof(content));
        ThrowIfDisposed();
        byte[] buffer = ArrayPool<byte>.Shared.Rent(content.Length);
        try {
            int length = PdfEncoding.Latin1GetBytes(content, buffer);
            length = PdfPageContentCompactor.Compact(buffer, length);
            if (!FitsInMemory(length)) return StoreSpilled(buffer, length);
            var bytes = new byte[length];
            Buffer.BlockCopy(buffer, 0, bytes, 0, length);
            return StoreCompacted(bytes);
        } finally {
            ArrayPool<byte>.Shared.Return(buffer);
        }
    }

    /// <summary>
    /// Stores a finished page and, when it stays in memory and another processor is free, starts compressing it
    /// after <paramref name="compressedPrefix"/>, the content the saved stream is expected to place before it.
    /// Pages are compressed in order on one thread-pool lane, so layout does not wait for them.
    /// </summary>
    internal PdfPageContentHandle Store(System.Text.StringBuilder content, string? compressedPrefix) {
        PdfPageContentHandle handle = Store(content);
        if (compressedPrefix != null && Environment.ProcessorCount > 1 && _entries[handle.Index].Bytes is { } bytes) {
            // The compressed copy counts against the memory limit until the save takes it. Deflate output stays
            // below this bound, so a page whose copy would not fit is left to the save.
            long reserve = bytes.LongLength + compressedPrefix.Length + (bytes.LongLength >> 10) + 64L;
            if (_memoryBytes + reserve > _memoryLimitBytes) return handle;
            _memoryBytes += reserve;
            _peakMemoryBytes = Math.Max(_peakMemoryBytes, _memoryBytes);
            var compression = new PageCompression(compressedPrefix, bytes, reserve);
            _compressionTail = (_compressionTail ?? Task.CompletedTask).ContinueWith(
                static (_, state) => ((PageCompression)state!).Run(), compression, CancellationToken.None,
                TaskContinuationOptions.DenyChildAttach, TaskScheduler.Default);
            _entries[handle.Index] = _entries[handle.Index].WithCompression(compression);
        }
        return handle;
    }

    /// <summary>
    /// Returns the page's compressed stream when it was compressed after exactly <paramref name="prefix"/>, which
    /// the saved stream places before the stored bytes. The caller compresses the page itself when the lane has
    /// not reached it, so saving never waits for queued work.
    /// </summary>
    internal bool TryTakeCompressed(PdfPageContentHandle handle, string prefix, out byte[] compressed) {
        ThrowIfDisposed();
        compressed = null!;
        if (handle.Index < 0 || handle.Index >= _entries.Count) return false;
        PageCompression? compression = _entries[handle.Index].Compression;
        if (compression == null || !string.Equals(compression.Prefix, prefix, StringComparison.Ordinal)) return false;
        byte[]? result = compression.Run();
        if (result == null) return false;
        compressed = result;
        _entries[handle.Index] = _entries[handle.Index].WithoutCompression();
        _memoryBytes -= compression.Reserve;
        return true;
    }

    // Queued work for discarded pages skips its compression and drops its input; nothing waits for it.
    private void DiscardCompressions() {
        for (int i = 0; i < _entries.Count; i++) _entries[i].Compression?.Discard();
    }

    private sealed class PageCompression {
        private readonly object _gate = new object();
        private byte[]? _content;
        private byte[]? _compressed;
        private volatile bool _discarded;

        internal PageCompression(string prefix, byte[] content, long reserve) { Prefix = prefix; _content = content; Reserve = reserve; }

        internal string Prefix { get; }
        internal long Reserve { get; }

        internal void Discard() => _discarded = true;

        internal byte[]? Run() {
            lock (_gate) {
                if (_discarded) {
                    _content = null;
                    return null;
                }
                if (_compressed == null) {
                    byte[] content = _content!;
                    if (Prefix.Length > 0) {
                        var joined = new byte[Prefix.Length + content.Length];
                        Encoding.ASCII.GetBytes(Prefix, 0, Prefix.Length, joined, 0);
                        Buffer.BlockCopy(content, 0, joined, Prefix.Length, content.Length);
                        content = joined;
                    }
                    _compressed = PdfFlateEncoder.Compress(content);
                    _content = null;
                }
                return _compressed;
            }
        }
    }

    private PdfPageContentHandle StoreBytes(byte[] bytes) {
        ThrowIfDisposed();
        int used = PdfPageContentCompactor.Compact(bytes);
        if (used < bytes.Length) Array.Resize(ref bytes, used);
        return StoreCompacted(bytes);
    }

    private PdfPageContentHandle StoreCompacted(byte[] bytes) {
        if (!FitsInMemory(bytes.Length)) return StoreSpilled(bytes, bytes.Length);
        _entries.Add(Entry.InMemory(bytes));
        _memoryBytes += bytes.LongLength;
        _peakMemoryBytes = Math.Max(_peakMemoryBytes, _memoryBytes);
        return new PdfPageContentHandle(_entries.Count - 1);
    }

    private bool FitsInMemory(int length) => _spillStream == null && _memoryBytes + length <= _memoryLimitBytes;

    private PdfPageContentHandle StoreSpilled(byte[] buffer, int length) {
        EnsureSpillStorage();
        _entries.Add(AppendToSpill(buffer, length));
        return new PdfPageContentHandle(_entries.Count - 1);
    }

    internal int GetLength(PdfPageContentHandle handle) => _entries[handle.Index].Length;

    /// <summary>
    /// Reads the stored bytes without decoding them. A page in memory lends its own array, which may be read again,
    /// so callers never change it. A spilled page is read into a pooled buffer: a busy page passes the size at which
    /// arrays move to the large object heap, where one array for every read of every page piles up until a full collection.
    /// </summary>
    internal PdfPageContentBytes ReadBytes(PdfPageContentHandle handle) {
        ThrowIfDisposed();
        if (handle.Index < 0 || handle.Index >= _entries.Count) throw new ArgumentOutOfRangeException(nameof(handle));
        Entry entry = _entries[handle.Index];
        if (entry.Bytes != null) return new PdfPageContentBytes(entry.Bytes, entry.Length, pooled: false);
        FileStream stream = _spillStream ?? throw new InvalidOperationException("Page-content spill storage is unavailable.");
        PdfPageContentBytes content = PdfPageContentBytes.Rent(entry.Length);
        try {
            _spillAtEnd = false;
            stream.Position = entry.Offset;
            ReadExactly(stream, content.Buffer, entry.Length);
            return content;
        } catch {
            content.Dispose();
            throw;
        }
    }

    internal string Read(PdfPageContentHandle handle) {
        using PdfPageContentBytes content = ReadBytes(handle);
        return PdfEncoding.Latin1GetString(content.Buffer, 0, content.Length);
    }

    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        DiscardCompressions();
        _entries.Clear();
        _memoryBytes = 0L;
        _peakMemoryBytes = 0L;
        _spillStream?.Dispose();
        _spillStream = null;
        if (_spillPath != null) {
            try { File.Delete(_spillPath); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            _spillPath = null;
        }
    }

    private void EnsureSpillStorage() {
        if (_spillStream != null) return;
        _spillStream = PdfTemporaryFile.Create(".pages", FileOptions.SequentialScan, out string path);
        _spillPath = path;
        _spillLength = 0L;
        _spillAtEnd = true;
        DiscardCompressions();
        for (int i = 0; i < _entries.Count; i++) {
            Entry entry = _entries[i];
            if (entry.Bytes != null) _entries[i] = AppendToSpill(entry.Bytes, entry.Length);
        }
        _memoryBytes = 0L;
    }

    private Entry AppendToSpill(byte[] bytes, int length) {
        FileStream stream = _spillStream ?? throw new InvalidOperationException("Page-content spill storage is unavailable.");
        if (!_spillAtEnd) {
            stream.Position = _spillLength;
            _spillAtEnd = true;
        }
        long offset = _spillLength;
        stream.Write(bytes, 0, length);
        _spillLength += length;
        return Entry.Spilled(offset, length);
    }

    private static void ReadExactly(Stream stream, byte[] bytes, int length) {
        int offset = 0;
        while (offset < length) {
            int count = stream.Read(bytes, offset, length - offset);
            if (count == 0) throw new EndOfStreamException("Page-content spill storage ended unexpectedly.");
            offset += count;
        }
    }

    private void ThrowIfDisposed() {
#pragma warning disable CA1513 // Newer helper is unavailable on netstandard2.0 and net472.
        if (_disposed) throw new ObjectDisposedException(nameof(PdfPageContentStore));
#pragma warning restore CA1513
    }

    private readonly struct Entry {
        private Entry(byte[]? bytes, long offset, int length, PageCompression? compression = null) {
            Bytes = bytes; Offset = offset; Length = length; Compression = compression;
        }
        internal byte[]? Bytes { get; }
        internal PageCompression? Compression { get; }
        internal Entry WithCompression(PageCompression compression) => new Entry(Bytes, Offset, Length, compression);
        internal Entry WithoutCompression() => new Entry(Bytes, Offset, Length);
        internal long Offset { get; }
        internal int Length { get; }
        internal static Entry InMemory(byte[] bytes) => new Entry(bytes, 0L, bytes.Length);
        internal static Entry Spilled(long offset, int length) => new Entry(null, offset, length);
    }
}

/// <summary>Page bytes on loan: only the first <see cref="Length"/> bytes of <see cref="Buffer"/> are content, until it is disposed.</summary>
internal sealed class PdfPageContentBytes : IDisposable {
    private byte[]? _buffer;
    private readonly bool _pooled;

    internal PdfPageContentBytes(byte[] buffer, int length, bool pooled) { _buffer = buffer; Length = length; _pooled = pooled; }

    internal static PdfPageContentBytes Rent(int length) => new PdfPageContentBytes(ArrayPool<byte>.Shared.Rent(length), length, pooled: true);

    internal int Length { get; }
    internal byte[] Buffer => _buffer ?? throw new ObjectDisposedException(nameof(PdfPageContentBytes));

    public void Dispose() {
        byte[]? buffer = _buffer;
        _buffer = null;
        if (_pooled && buffer != null) ArrayPool<byte>.Shared.Return(buffer);
    }
}

internal readonly struct PdfPageContentHandle {
    internal PdfPageContentHandle(int index) { Index = index; }
    internal int Index { get; }
}
