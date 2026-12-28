using OfficeIMO.Archives.Compression;
using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>Settings for <see cref="TarArchiveWriter"/>.</summary>
internal sealed class TarArchiveWriterOptions : ArchiveWriterOptions {
    /// <summary>Compression wrapped around the whole archive: <see cref="ArchiveCompression.Stored"/> (plain TAR, the default),
    /// <see cref="ArchiveCompression.GZip"/> (no file name, zero MTIME), <see cref="ArchiveCompression.Zstandard"/>,
    /// <see cref="ArchiveCompression.Lz4"/>, <see cref="ArchiveCompression.BZip2"/>, <see cref="ArchiveCompression.Xz"/>,
    /// <see cref="ArchiveCompression.Lzip"/> or <see cref="ArchiveCompression.Brotli"/>.</summary>
    public ArchiveCompression Compression { get; set; } = ArchiveCompression.Stored;

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() => CopySharedTo(new TarArchiveWriterOptions {
        Compression = Compression
    });
}

/// <summary>Writes POSIX TAR archives: ustar headers, with pax extended headers for long or non-ASCII names, sizes of
/// 8 GiB or more and times outside the ustar range. With the default options the output depends only on the entries:
/// owner and group are 0 with empty names, modes are 0644 for files and 0755 for directories unless an entry sets its own,
/// and times are fixed. Symbolic links (type 2) and hard links to earlier files (type 1) are stored, with a pax "linkpath"
/// record for targets that do not fit the 100-byte ASCII field.</summary>
/// <remarks>The archive ends with two zero blocks and is padded to a 10,240-byte record, as GNU tar and bsdtar do.
/// Member names pass the same path checks as extraction.</remarks>
internal sealed class TarArchiveWriter : ArchiveWriter {
    private const int Block = OfficeTarFormat.Block;
    private const int CopyBytes = 81920;
    private static readonly byte[] Zeros = new byte[Block];

    private readonly Stream _destination;
    private readonly Stream _output;
    private readonly bool _leaveOpen;
    private readonly TarArchiveWriterOptions _options;
    private readonly ArchivePaths _paths;
    private readonly HashSet<string> _files = new(StringComparer.Ordinal);
    // Refilled for every member.
    private readonly byte[] _header = new byte[Block];
    private byte[] _copyBuffer = Array.Empty<byte>();
    private long _written;
    private bool _finished;
    private bool _faulted;
    private bool _disposed;

    /// <summary>Starts an archive at the destination's current position.</summary>
    public TarArchiveWriter(Stream destination, TarArchiveWriterOptions? options = null, bool leaveOpen = false)
        : base(new ArchiveFormat(ArchiveContainer.Tar, options?.Compression ?? ArchiveCompression.Stored), options) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        _destination = destination; _leaveOpen = leaveOpen;
        _options = options ?? new TarArchiveWriterOptions();
        _paths = _options.CreatePaths();
        _output = _options.Compression switch {
            ArchiveCompression.Stored => destination,
            ArchiveCompression.GZip => new GZipWriteStream(destination, new GZipWriterOptions { CompressionLevel = _options.CompressionLevel }, leaveOpen: true),
            ArchiveCompression.Zstandard => ZstandardArchive.CreateWriter(destination, _options.CompressionLevel, leaveOpen: true, _options.Parts),
            ArchiveCompression.Lz4 => Lz4Archive.CreateWriter(destination, _options.CompressionLevel, leaveOpen: true),
            ArchiveCompression.BZip2 => BZip2Archive.CreateWriter(destination, _options.CompressionLevel, leaveOpen: true),
            ArchiveCompression.Brotli => BrotliArchive.CreateWriter(destination, _options.CompressionLevel, leaveOpen: true),
            ArchiveCompression.Xz => XzArchive.CreateWriter(destination, _options.CompressionLevel, leaveOpen: true, _options.Parts),
            ArchiveCompression.Lzip => LzipArchive.CreateWriter(destination, _options.CompressionLevel, leaveOpen: true),
            _ => throw new ArgumentOutOfRangeException(nameof(options),
                "TAR writing supports Stored, GZip, Zstandard, Lz4, BZip2, Xz, Lzip and Brotli compression.")
        };
    }

    /// <summary>Adds an explicit directory member.</summary>
    internal void AddDirectory(string path, DateTimeOffset? lastWriteTime = null, int mode = ArchiveWriteEntry.DefaultDirectoryMode,
        byte[]? extensions = null) {
        ThrowIfUnavailable();
        ArgumentNullException.ThrowIfNull(path);
        string normalized = _paths.AddDirectory(path.TrimEnd('/', '\\'));
        Guard(() => WriteHeader(normalized + "/", '5', 0, lastWriteTime, mode, extensions: extensions));
    }

    /// <summary>Adds one file member from memory.</summary>
    internal void AddFile(string path, byte[] content, DateTimeOffset? lastWriteTime = null) {
        ArgumentNullException.ThrowIfNull(content);
        using var source = new MemoryStream(content, writable: false);
        AddFile(path, source, lastWriteTime);
    }

    /// <summary>Adds one file member from the stream's current position to its end. A nonseekable stream is staged first
    /// so the header can carry its size. The stream is left open.</summary>
    internal void AddFile(string path, Stream content, DateTimeOffset? lastWriteTime = null, CancellationToken cancellationToken = default) {
        ThrowIfUnavailable();
        ArgumentNullException.ThrowIfNull(content);
        string normalized = ValidateFile(path);
        Guard(() => WriteFile(normalized, content, lastWriteTime, cancellationToken, ArchiveWriteEntry.DefaultFileMode));
    }

    private void WriteFile(string path, Stream content, DateTimeOffset? lastWriteTime, CancellationToken token, int mode,
        byte[]? extensions = null) {
        token.ThrowIfCancellationRequested();
        _files.Add(path);
        if (content.CanSeek) {
            long length = content.Length - content.Position;
            WriteHeader(path, '0', length, lastWriteTime, mode, extensions: extensions);
            if (Copy(content, length, token) != length || content.ReadByte() != -1)
                throw new IOException("The source stream changed length while it was archived: " + path);
            Pad(length);
            return;
        }

        using var staged = new ArchiveSpillStream();
        byte[] buffer = CopyBuffer(CopyBytes);
        while (true) {
            token.ThrowIfCancellationRequested();
            int read = content.Read(buffer, 0, buffer.Length);
            if (read == 0) break;
            staged.Write(buffer, 0, read);
        }
        token.ThrowIfCancellationRequested();
        staged.Position = 0;
        WriteHeader(path, '0', staged.Length, lastWriteTime, mode, extensions: extensions);
        Copy(staged, staged.Length, token);
        Pad(staged.Length);
    }

    /// <summary>Adds one described entry.</summary>
    private protected override void AddCore(ArchiveWriteEntry entry, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(entry);
        if (entry.IsDirectory) { AddDirectory(entry.Path, entry.LastWriteTime, entry.Mode, PaxRecords(entry)); return; }
        ThrowIfUnavailable();
        string path = ValidateFile(entry.Path);
        if (entry.Kind == ArchiveEntryKind.SymbolicLink) {
            Guard(() => WriteHeader(path, '2', 0, entry.LastWriteTime, entry.Mode, entry.LinkTarget, PaxRecords(entry)));
            return;
        }
        if (entry.Kind == ArchiveEntryKind.HardLink) {
            string target = entry.LinkTarget!.Replace('\\', '/');
            if (!_files.Contains(target)) throw new ArgumentException("A hard link must name a file added earlier to the archive: " + target, nameof(entry));
            Guard(() => WriteHeader(path, '1', 0, entry.LastWriteTime, entry.Mode, target, PaxRecords(entry)));
            return;
        }
        Guard(() => {
            cancellationToken.ThrowIfCancellationRequested();
            if (entry.Content is { } bytes) {
                _files.Add(path);
                WriteHeader(path, '0', bytes.Length, entry.LastWriteTime, entry.Mode, extensions: PaxRecords(entry));
                for (int offset = 0, count; offset < bytes.Length; offset += count) {
                    cancellationToken.ThrowIfCancellationRequested();
                    count = Math.Min(CopyBytes, bytes.Length - offset);
                    Write(bytes, offset, count);
                }
                Pad(bytes.Length);
                return;
            }
            using Stream content = entry.OpenContent();
            WriteFile(path, content, entry.LastWriteTime, cancellationToken, entry.Mode, PaxRecords(entry));
        });
    }

    /// <summary>Writes the end-of-archive blocks, record padding and the wrapper trailer, if any. Dispose also finishes.</summary>
    private protected override void FinishCore(CancellationToken cancellationToken) {
        if (_finished) return;
        ThrowIfUnavailable();
        Guard(() => {
            long end = _written + 2 * Block;
            long padded = (end + OfficeTarFormat.Record - 1) / OfficeTarFormat.Record * OfficeTarFormat.Record;
            WriteZeros(padded - _written);
            if (!ReferenceEquals(_output, _destination)) _output.Dispose();
            _destination.Flush();
            _finished = true;
        });
    }

    /// <inheritdoc />
    private protected override bool CoreFaulted => _faulted;

    /// <inheritdoc />
    protected override void Dispose(bool disposing) {
        if (_disposed || !disposing) return;
        try {
            FinishOnDispose();
        } finally {
            _disposed = true;
            if (!_leaveOpen) _destination.Dispose();
        }
    }

    private string ValidateFile(string path) {
        ArgumentNullException.ThrowIfNull(path);
        if (path.EndsWith("/", StringComparison.Ordinal) || path.EndsWith("\\", StringComparison.Ordinal))
            throw new ArgumentException("File member names cannot end with a separator; use AddDirectory.", nameof(path));
        return _paths.Add(path);
    }

    private void Guard(Action write) {
        try { write(); } catch { _faulted = true; throw; }
    }

    private void WriteHeader(string name, char type, long size, DateTimeOffset? lastWriteTime, int mode, string? linkName = null,
        byte[]? extensions = null) {
        long seconds = (_options.Resolve(lastWriteTime) ?? DateTimeOffset.FromUnixTimeSeconds(0)).ToUnixTimeSeconds();
        _written += OfficeTarFormat.WriteHeader(_output, _header, name, type, size, seconds, mode, linkName, extensions);
    }

    private byte[]? PaxRecords(ArchiveWriteEntry entry) =>
        entry.IsKeptTarMember && _options.Resolve(entry.LastWriteTime) is { } time && time.UtcTicks % TimeSpan.TicksPerSecond != 0
            ? OfficeTarFormat.AppendTime(entry.TarExtensions, time) : entry.TarExtensions;

    private long Copy(Stream source, long length, CancellationToken token) {
        byte[] buffer = CopyBuffer(length);
        long copied = 0;
        while (copied < length) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(buffer, 0, (int)Math.Min(buffer.Length, length - copied));
            if (read == 0) break;
            Write(buffer, 0, read);
            copied += read;
        }
        return copied;
    }

    private byte[] CopyBuffer(long length) {
        int size = (int)Math.Min(CopyBytes, length);
        if (_copyBuffer.Length < size) _copyBuffer = new byte[size];
        return _copyBuffer;
    }

    private void Pad(long length) => WriteZeros(OfficeTarFormat.Padding(length));

    private void WriteZeros(long count) {
        while (count > 0) {
            int chunk = (int)Math.Min(count, Block);
            Write(Zeros, 0, chunk);
            count -= chunk;
        }
    }

    private void Write(byte[] buffer, int offset, int count) {
        _output.Write(buffer, offset, count);
        _written += count;
    }

    private void ThrowIfUnavailable() {
        if (_disposed) throw new ObjectDisposedException(nameof(TarArchiveWriter));
        if (_faulted) throw new InvalidOperationException("A previous member failed; the TAR archive is incomplete.");
        if (_finished) throw new InvalidOperationException("The TAR archive is already finished.");
    }
}
