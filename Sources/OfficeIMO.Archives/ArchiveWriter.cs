using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>Writes an archive: create one with <see cref="Create(Stream, ArchiveFormat, ArchiveWriterOptions?)"/>,
/// add entries in order, then call <see cref="Complete"/> or dispose the writer. ZIP, TAR (plain or compressed), 7z, CAB,
/// ar, cpio and ISO 9660 archives can be written; single compressed streams are written by
/// <see cref="ArchiveCodec.Compress(Stream, Stream, ArchiveCompression, ArchiveCompressionOptions?, CancellationToken)"/>.</summary>
/// <remarks>The asynchronous methods read entry content and write the archive asynchronously; encoding runs on the calling
/// thread. Formats that need the whole member list (7z, CAB, ar, cpio and ISO 9660) stage added content and write the
/// archive when it is finished.</remarks>
public abstract class ArchiveWriter : IDisposable, IAsyncDisposable {
    private ArchiveOutputStream? _output;
    private ArchiveWriterOptions _settings = new();
    private Action? _publish;
    private Action? _abandon;
    private bool _finished, _disposed;
    private int _entries;
    private long _bytes;
    private readonly System.Diagnostics.Stopwatch _timer = System.Diagnostics.Stopwatch.StartNew();
    private OfficeConversionReport? _report;

    private protected ArchiveWriter(ArchiveFormat format, ArchiveWriterOptions? options) {
        Format = format;
        _settings = options ?? new ArchiveWriterOptions();
    }

    /// <summary>The format being written.</summary>
    public ArchiveFormat Format { get; }

    /// <summary>Whether an entry failed. A faulted writer does not finish the archive when it is disposed.</summary>
    private protected bool Faulted { get; private set; }

    /// <summary>Starts writing an archive to a stream.</summary>
    /// <param name="stream">A writable stream. The archive is written from its current position.</param>
    /// <param name="format">The archive format, for example <see cref="ArchiveFormat.Zip"/> or <see cref="ArchiveFormat.TarGZip"/>.</param>
    /// <param name="options">Shared settings, or the format's own options class (<see cref="ZipArchiveWriterOptions"/>,
    /// <see cref="SevenZipArchiveWriterOptions"/>, <see cref="CabArchiveWriterOptions"/>, <see cref="CpioArchiveWriterOptions"/> or <see cref="Iso9660ArchiveWriterOptions"/>).</param>
    /// <exception cref="ArgumentException">The format is not an archive container, or the options belong to another format.</exception>
    /// <remarks><see cref="ArchiveWriterOptions.LeaveOpen"/> keeps the stream open after the writer is disposed.</remarks>
    public static ArchiveWriter Create(Stream stream, ArchiveFormat format, ArchiveWriterOptions? options = null) {
        ArchiveWriterOptions settings = ArchiveWriterOptions.Snapshot(options);
        if (settings.VolumeSize != null)
            throw new ArgumentException("Volumes are written to files; use Create with a destination path.", nameof(options));
        return Create(stream, format, settings, settings.LeaveOpen, volumeSize: 0);
    }

    private static ArchiveWriter Create(Stream stream, ArchiveFormat format, ArchiveWriterOptions options, bool leaveOpen,
        long volumeSize) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(stream));
        var output = new ArchiveOutputStream(stream, leaveOpen, options.MaxOutputBytes);
        ArchiveWriter writer = format.Container switch {
            ArchiveContainer.Zip when format.Compression == ArchiveCompression.Stored =>
                new ZipArchiveWriter(output, Specific<ZipArchiveWriterOptions>(options, format), leaveOpen: false, volumeSize),
            ArchiveContainer.SevenZip when format.Compression == ArchiveCompression.Stored =>
                new SevenZipArchiveWriter(output, Specific<SevenZipArchiveWriterOptions>(options, format), leaveOpen: false),
            ArchiveContainer.Cpio when format.Compression == ArchiveCompression.Stored =>
                new CpioArchiveWriter(output, Specific<CpioArchiveWriterOptions>(options, format), leaveOpen: false),
            ArchiveContainer.Iso9660 when format.Compression == ArchiveCompression.Stored =>
                new Iso9660ArchiveWriter(output, Specific<Iso9660ArchiveWriterOptions>(options, format), leaveOpen: false),
            ArchiveContainer.Cab when format.Compression == ArchiveCompression.Stored =>
                new CabArchiveWriter(output, Specific<CabArchiveWriterOptions>(options, format), leaveOpen: false),
            ArchiveContainer.Ar when format.Compression == ArchiveCompression.Stored =>
                new ArArchiveWriter(output, Specific<ArArchiveWriterOptions>(options, format), leaveOpen: false),
            ArchiveContainer.Tar => new TarArchiveWriter(output, Specific<TarArchiveWriterOptions>(options, format, tar => {
                if (tar.Compression != ArchiveCompression.Stored && tar.Compression != format.Compression)
                    throw new ArgumentException("The TAR compression comes from the archive format.", nameof(options));
                tar.Compression = format.Compression;
            }), leaveOpen: false),
            _ => throw new ArgumentException("Archives can be written as ZIP, TAR (plain or compressed), 7z, CAB, ar, cpio or ISO 9660, not "
                + format + ". Use ArchiveCodec.Compress for a single compressed stream.", nameof(format))
        };
        writer._output = output;
        return writer;
    }

    /// <summary>Starts writing an archive to a new file. The archive is written to a private temporary file beside it and
    /// moved into place when it is finished, so the path never holds a partial archive. Disposing the
    /// writer finishes an archive that was not completed. After an entry or <see cref="Complete"/> failed or was cancelled, it
    /// leaves no file and keeps an existing one instead. Only an entry that asks for its own compression in a format
    /// other than ZIP is refused without failing the writer: disposal still finishes the archive with the entries added
    /// before it. A <see cref="OfficeOutputOptions.Progress"/> callback that throws after the finished archive is in place doesn't
    /// undo it. An existing file is replaced unless
    /// <see cref="OfficeOutputOptions.FileConflict"/> is <see cref="OfficeFileConflictPolicy.Fail"/>. With <see cref="ArchiveWriterOptions.VolumeSize"/> set, the
    /// finished archive is published as volumes instead, which never replace existing files.</summary>
    /// <inheritdoc cref="Create(Stream, ArchiveFormat, ArchiveWriterOptions?)"/>
    /// <exception cref="IOException">The destination already exists and may not be replaced.</exception>
    public static ArchiveWriter Create(string path, ArchiveFormat format, ArchiveWriterOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArchiveWriterOptions settings = ArchiveWriterOptions.Snapshot(options);
        string target = Path.GetFullPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(settings.FileConflict, nameof(OfficeOutputOptions.FileConflict), target);
        long volumeSize = settings.VolumeSize ?? 0;
        if (Directory.Exists(target)) throw new IOException("The archive destination is a directory: " + target);
        if (volumeSize > 0 && File.Exists(target)) throw new IOException("Archive volumes require a new destination path: " + target);
        bool zipVolumes = volumeSize > 0 && format.Container == ArchiveContainer.Zip;
        if (volumeSize > 0) ArchiveVolumeFiles.CheckAbsent(target, zipVolumes);
        string directory = Path.GetDirectoryName(target) ?? throw new ArgumentException("The destination must have a parent directory.", nameof(path));
        Directory.CreateDirectory(directory);
        string staged = Path.Combine(directory, ".officeimo-archive-" + Guid.NewGuid().ToString("N") + ".tmp");
        var file = new FileStream(staged, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 81920, useAsync: true);
        ArchiveWriter writer;
        try {
            writer = Create(file, format, settings, leaveOpen: true, volumeSize);
        } catch {
            file.Dispose();
            File.Delete(staged);
            throw;
        }
        writer._publish = () => {
            file.Dispose();
            if (volumeSize == 0) {
                OfficeFileCommit.CommitTemporaryFile(staged, target, conflict);
                writer.PublishedPaths = new[] { target };
                return;
            }
            IReadOnlyList<long>? zipStarts = zipVolumes ? ((ZipArchiveWriter)writer).VolumeStarts : null;
            try {
                writer.PublishedPaths = ArchiveVolumeFiles.Publish(staged, target, zipStarts, volumeSize);
            } finally {
                File.Delete(staged);
            }
        };
        writer._abandon = () => {
            file.Dispose();
            if (File.Exists(staged)) File.Delete(staged);
        };
        return writer;
    }

    /// <summary>Writes the files and subfolders of a folder to a new archive, at its top level. An existing archive at
    /// <paramref name="path"/> is replaced unless <see cref="OfficeOutputOptions.FileConflict"/> says otherwise, and never becomes part of
    /// the new one.</summary>
    /// <remarks>The archive holds what <see cref="ArchiveWriteEntry.FromDirectory"/> lists by default: file times and Unix permissions
    /// are left out, so the same content gives the same bytes, and symbolic links are refused. CAB archives have no
    /// place for empty folders, and an ar archive holds only files directly in the source folder. To choose those or to combine folders,
    /// add its entries to a writer from <see cref="Create(string, ArchiveFormat, ArchiveWriterOptions?)"/>.</remarks>
    /// <param name="sourceDirectory">The folder to archive.</param>
    /// <param name="path">The archive to write.</param>
    /// <param name="format">The archive format. Null takes it from the file name, for example ZIP for <c>.zip</c> and TAR with
    /// gzip for <c>.tar.gz</c>.</param>
    /// <param name="options">Shared settings, or the format's own options class.</param>
    /// <param name="cancellationToken">Cancels the work. No archive is left behind and an existing one stays.</param>
    /// <returns>The format written, the number of entries and the published files.</returns>
    /// <exception cref="ArgumentException">The format is null and the file name doesn't tell it, or it can't hold several files.</exception>
    public static OfficeConversionReport CreateFromDirectory(string sourceDirectory, string path, ArchiveFormat? format = null,
        ArchiveWriterOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceDirectory);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArchiveFormat target = format ?? ArchiveFormat.FromFileName(path)
            ?? throw new ArgumentException("The file name doesn't tell the archive format. Pass the format or use an extension such as .zip.", nameof(path));
        IReadOnlyList<ArchiveWriteEntry> entries = ArchiveWriteSource.FromDirectory(sourceDirectory, false, false, null, false,
            cancellationToken, excludedFile: Path.GetFullPath(path));
        using ArchiveWriter writer = Create(path, target, options);
        try {
            foreach (ArchiveWriteEntry entry in entries) {
                cancellationToken.ThrowIfCancellationRequested();
                // CAB and ar have no folder records. The file paths carry the folders.
                if (entry.IsDirectory && target.Container is (ArchiveContainer.Cab or ArchiveContainer.Ar)) continue;
                writer.Add(entry, cancellationToken);
            }
            return writer.Complete(cancellationToken);
        } catch {
            writer.Abandon();
            throw;
        }
    }

    /// <summary>The files a writer created by <see cref="Create(string, ArchiveFormat, ArchiveWriterOptions?)"/> published once
    /// it finished: the destination, or its volumes in order. Empty before then and for stream writers.</summary>
    public IReadOnlyList<string> PublishedPaths { get; private set; } = Array.Empty<string>();

    /// <summary>Adds one file or directory entry.</summary>
    /// <exception cref="NotSupportedException">The entry asks for a member compression the format cannot apply.</exception>
    public void Add(ArchiveWriteEntry entry, CancellationToken cancellationToken = default) {
        CheckEntry(entry);
        ArchiveWriteEntry written = entry;
        CountingStream? counter = null;
        if (_settings.Progress != null && entry.Kind == ArchiveEntryKind.File && entry.KnownLength == null)
            written = entry.WithContent(() => counter = new CountingStream(entry.OpenContent()));
        try {
            AddCore(written, cancellationToken);
            _entries++;
            _bytes += entry.KnownLength ?? counter?.Count ?? 0;
            _settings.Progress?.Report(new OfficeProgress(OfficeProgressStage.Rendering, _entries, name: entry.Path, completedBytes: _bytes));
        } catch {
            // Also when the caller's content or progress callback throws: for the caller this call failed.
            Faulted = true;
            throw;
        }
    }

    /// <summary>Adds one entry, reading its content and writing the archive asynchronously.</summary>
    /// <inheritdoc cref="Add(ArchiveWriteEntry, CancellationToken)"/>
    public async Task AddAsync(ArchiveWriteEntry entry, CancellationToken cancellationToken = default) {
        CheckEntry(entry);
        ArchiveSpillStream? staged = null;
        try {
            ArchiveWriteEntry written = entry;
            if (entry.Kind == ArchiveEntryKind.File && entry.KnownLength == null) {
                staged = new ArchiveSpillStream();
                using (Stream content = entry.OpenContent()) await content.CopyToAsync(staged, 81920, cancellationToken).ConfigureAwait(false);
                staged.Position = 0;
                ArchiveSpillStream ready = staged;
                written = entry.WithContent(() => new NonClosingStream(ready));
            }
            ArchiveOutputStream? output = _output;
            output?.BeginBuffering();
            try {
                Add(written, cancellationToken);
            } finally {
                output?.EndBuffering();
            }
            if (output != null) await output.DrainAsync(cancellationToken).ConfigureAwait(false);
        } catch {
            // Reading the content or draining the output failed, so the archive is incomplete.
            Faulted = true;
            throw;
        } finally {
            staged?.Dispose();
        }
    }

    /// <summary>Completes the archive and publishes a file destination. Dispose also completes it unless an earlier call failed or was cancelled.</summary>
    /// <param name="cancellationToken">Cancels before the remaining bytes are written.</param>
    /// <returns>The format written, the number of entries and, for a file destination, the published files: the archive
    /// or its volumes in order. Calling it again returns the same report.</returns>
    public OfficeConversionReport Complete(CancellationToken cancellationToken = default) {
        if (_finished) return _report!;
        ThrowIfClosed();
        try {
            cancellationToken.ThrowIfCancellationRequested();
            FinishCore();
            _output?.Flush();
        } catch {
            Faulted = true;
            throw;
        }
        _finished = true;
        return Publish();
    }

    /// <summary>Completes the archive, writing its remaining bytes asynchronously.</summary>
    /// <inheritdoc cref="Complete(CancellationToken)"/>
    public async Task<OfficeConversionReport> CompleteAsync(CancellationToken cancellationToken = default) {
        if (_finished) return _report!;
        ThrowIfClosed();
        try {
            cancellationToken.ThrowIfCancellationRequested();
            ArchiveOutputStream? output = _output;
            output?.BeginBuffering();
            try {
                FinishCore();
            } finally {
                output?.EndBuffering();
            }
            if (output != null) {
                await output.DrainAsync(cancellationToken).ConfigureAwait(false);
                await output.FlushAsync(cancellationToken).ConfigureAwait(false);
            }
        } catch {
            Faulted = true;
            throw;
        }
        _finished = true;
        return Publish();
    }

    private OfficeConversionReport Publish() {
        _publish?.Invoke();
        _publish = null; _abandon = null;
        string target = Format.ToString();
        var report = new OfficeConversionReport("Archive entries", target, PublishedPaths.Count > 0 ? PublishedPaths[0] : null,
            _entries, _timer.Elapsed);
        _report = PublishedPaths.Count > 1 ? report.WithOutputFiles(PublishedPaths) : report;
        _settings.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, _entries, _entries,
            destinationPath: PublishedPaths.Count > 0 ? PublishedPaths[PublishedPaths.Count - 1] : null, completedBytes: _bytes));
        return _report;
    }

    /// <summary>Finishes the archive unless an earlier call failed or was cancelled, then releases the destination unless it was left open.</summary>
    public void Dispose() {
        if (_disposed) return;
        try {
            Dispose(true);
        } finally {
            _disposed = true;
            _abandon?.Invoke();
            _publish = null; _abandon = null;
            GC.SuppressFinalize(this);
        }
    }

    /// <summary>Finishes the archive asynchronously unless an earlier call failed or was cancelled, then releases the destination unless it was left open.</summary>
    public async ValueTask DisposeAsync() {
        if (_disposed) return;
        if (!_finished && !Faulted && !CoreFaulted) {
            try {
                await CompleteAsync().ConfigureAwait(false);
            } catch {
                Dispose();
                throw;
            }
        }
        Dispose();
    }

    private protected abstract void AddCore(ArchiveWriteEntry entry, CancellationToken cancellationToken);

    private protected abstract void FinishCore();

    /// <summary>Whether the format writer stopped after a failed write, so it must not be finished.</summary>
    private protected abstract bool CoreFaulted { get; }

    /// <summary>Finishes the archive unless a write failed, then releases the writer's resources. Overrides call
    /// <see cref="FinishOnDispose"/> first.</summary>
    protected abstract void Dispose(bool disposing);

    /// <summary>Finishes an unfinished archive during disposal unless a write failed.</summary>
    private protected void FinishOnDispose() {
        if (!_finished && !Faulted && !CoreFaulted) Complete();
    }

    /// <summary>Stops disposal from finishing an archive whose operation failed or was cancelled.</summary>
    internal void Abandon() => Faulted = true;

    // Refuses an entry before anything of it is read or written, so the writer stays usable.
    private void CheckEntry(ArchiveWriteEntry entry) {
        ArgumentNullException.ThrowIfNull(entry);
        ThrowIfClosed();
        if (entry.Compression.HasValue && Format.Container != ArchiveContainer.Zip)
            throw new NotSupportedException("Per-entry compression applies to ZIP archives only.");
    }

    private void ThrowIfClosed() {
        if (_disposed) throw new ObjectDisposedException(GetType().Name);
        if (_finished) throw new InvalidOperationException("The archive is already finished.");
        if (Faulted || CoreFaulted) throw new InvalidOperationException("An earlier write failed or was cancelled, so the archive cannot be extended or finished.");
    }

    internal static T Specific<T>(ArchiveWriterOptions options, ArchiveFormat format, Action<T>? adjust = null)
        where T : ArchiveWriterOptions, new() {
        T specific;
        if (options is T own) {
            specific = (T)own.Clone();
        } else if (options.GetType() == typeof(ArchiveWriterOptions)) {
            specific = options.CopySharedTo(new T());
        } else {
            throw new ArgumentException(options.GetType().Name + " does not apply to " + format + " archives.", nameof(options));
        }
        adjust?.Invoke(specific);
        specific.Validate();
        return specific;
    }

    private sealed class CountingStream : Stream {
        private readonly Stream _inner;
        internal CountingStream(Stream inner) => _inner = inner;
        internal long Count { get; private set; }
        public override bool CanRead => _inner.CanRead;
        public override bool CanSeek => _inner.CanSeek;
        public override bool CanWrite => false;
        public override long Length => _inner.Length;
        public override long Position { get => _inner.Position; set => _inner.Position = value; }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) {
            int read = _inner.Read(buffer, offset, count);
            Count += read;
            return read;
        }
        public override long Seek(long offset, SeekOrigin origin) => _inner.Seek(offset, origin);
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }

    private sealed class NonClosingStream : Stream {
        private readonly Stream _inner;
        internal NonClosingStream(Stream inner) => _inner = inner;
        public override bool CanRead => true;
        public override bool CanSeek => _inner.CanSeek;
        public override bool CanWrite => false;
        public override long Length => _inner.Length;
        public override long Position { get => _inner.Position; set => _inner.Position = value; }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => _inner.Read(buffer, offset, count);
        public override long Seek(long offset, SeekOrigin origin) => _inner.Seek(offset, origin);
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}

/// <summary>The destination as the format writers see it. Writes pass straight through, except during an asynchronous
/// call, when they are collected (in memory up to 8 MiB, then in a private temporary file) and then written to the real
/// destination asynchronously.</summary>
internal sealed class ArchiveOutputStream : Stream {
    private readonly Stream _destination;
    private readonly bool _leaveOpen;
    private ArchiveSpillStream? _pending;
    private readonly long _maxOutputBytes;
    private bool _buffering;
    private long _position;

    internal ArchiveOutputStream(Stream destination, bool leaveOpen, long maxOutputBytes = long.MaxValue) {
        _destination = destination; _leaveOpen = leaveOpen;
        _maxOutputBytes = maxOutputBytes;
    }

    internal void BeginBuffering() => _buffering = true;
    internal void EndBuffering() => _buffering = false;

    internal async Task DrainAsync(CancellationToken token) {
        ArchiveSpillStream? pending = _pending;
        if (pending == null) return;
        _pending = null;
        using (pending) {
            pending.Position = 0;
            await pending.CopyToAsync(_destination, 81920, token).ConfigureAwait(false);
        }
    }

    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => true;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => _position; set => throw new NotSupportedException(); }
    public override void Flush() {
        if (!_buffering) _destination.Flush();
    }
    public override Task FlushAsync(CancellationToken cancellationToken) => _destination.FlushAsync(cancellationToken);
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    internal static OfficeLimitExceededException TooLarge(long maximum) =>
        new(OfficeLimitOwners.Output, nameof(OfficeOutputOptions.MaxOutputBytes), maximum, null, "The output is larger than MaxOutputBytes (" +
            maximum.ToString(System.Globalization.CultureInfo.InvariantCulture) + ") allows.");
    public override void Write(byte[] buffer, int offset, int count) {
        if (_position > _maxOutputBytes - count) throw TooLarge(_maxOutputBytes);
        if (_buffering) (_pending ??= new ArchiveSpillStream()).Write(buffer, offset, count);
        else _destination.Write(buffer, offset, count);
        _position += count;
    }
    protected override void Dispose(bool disposing) {
        if (disposing) {
            _pending?.Dispose();
            if (!_leaveOpen) _destination.Dispose();
        }
        base.Dispose(disposing);
    }
}

/// <summary>Collects entries for writers that need the whole member list before writing, then writes them at Complete.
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
    private long _copiedBytes, _largestFile;
    private byte[] _copyBuffer = Array.Empty<byte>();
    private bool _finished, _faulted, _disposed;

    /// <param name="destination">The archive destination.</param>
    /// <param name="leaveOpen">Whether disposal leaves the destination open.</param>
    /// <param name="write">Writes the collected entries at Complete.</param>
    /// <param name="checkSizes">Receives the entry's copied length and the total copied so far after each block, and
    /// throws when the format cannot hold them, so an oversized source stops copying instead of filling temporary
    /// storage before Complete rejects it.</param>
    internal ArchiveWriteBuffer(Stream destination, bool leaveOpen, Action<Stream, IReadOnlyList<ArchiveWriteEntry>> write,
        Action<long, long>? checkSizes = null) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        _destination = destination; _leaveOpen = leaveOpen; _write = write; _checkSizes = checkSizes;
    }

    /// <summary>Accepts an entry, copying file content now so the source can be released before Complete. A failed or
    /// cancelled copy faults the writer, so disposal does not publish an archive without that entry.</summary>
    internal void Add(ArchiveWriteEntry entry, CancellationToken token) {
        ThrowIfUnavailable();
        ArgumentNullException.ThrowIfNull(entry);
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

    internal void AddFile(string path, Stream content, DateTimeOffset? lastWriteTime, CancellationToken token) {
        ThrowIfUnavailable();
        ArgumentNullException.ThrowIfNull(path);
        ArgumentNullException.ThrowIfNull(content);
        Stage(token, () => ArchiveWriteEntry.File(path, Copy(path, content, token), lastWriteTime));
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
    internal long LargestGroup(long limit) => Math.Min(_copiedBytes, Math.Max(limit, _largestFile));

    private const int CopyBytes = 81920;

    private Func<Stream> Copy(byte[] content, CancellationToken token) {
        _checkSizes?.Invoke(content.LongLength, checked(_copiedBytes + content.LongLength));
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
        if (_checkSizes != null && content.CanSeek) {
            long remaining = content.Length - content.Position;
            if (remaining < 0) throw new IOException("An archive member starts beyond the end of its stream: " + path);
            _checkSizes(remaining, checked(_copiedBytes + remaining));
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
            _checkSizes?.Invoke(length, _copiedBytes);
            _store.Write(buffer, 0, read);
        }
        token.ThrowIfCancellationRequested();
        return Staged(start, length);
    }

    private Func<Stream> Staged(long start, long length) {
        _largestFile = Math.Max(_largestFile, length);
        return () => new StagedReadStream(_store, start, length);
    }

    internal bool Faulted => _faulted;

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

    /// <summary>Releases the staged content. The owning writer decides whether to finish first: an entry it refused
    /// before staging must not be published as an archive without that entry.</summary>
    internal void Dispose() {
        if (_disposed) return;
        _disposed = true;
        try {
            _store.Dispose();
        } finally {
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
