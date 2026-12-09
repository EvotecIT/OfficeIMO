namespace OfficeIMO.Archives;

/// <summary>One file or directory to write into an archive that supports that entry kind.</summary>
public sealed class ArchiveWriteEntry {
    private readonly byte[]? _content;
    private readonly Func<Stream>? _open;

    private ArchiveWriteEntry(string path, bool isDirectory, byte[]? content, Func<Stream>? open, DateTimeOffset? lastWriteTime,
        int unixExecuteBits = 0, ArchiveCompression? compression = null) {
        ArgumentNullException.ThrowIfNull(path);
        if ((unixExecuteBits & ~0x49) != 0) throw new ArgumentOutOfRangeException(nameof(unixExecuteBits));
        UnixExecuteBits = unixExecuteBits;
        Path = path; IsDirectory = isDirectory; _content = content; _open = open; LastWriteTime = lastWriteTime;
        Compression = compression;
    }

    /// <summary>A file whose complete content is already in memory.</summary>
    /// <param name="path">Relative member path.</param>
    /// <param name="content">The file's bytes.</param>
    /// <param name="lastWriteTime">Modification time, unless the writer options fix one.</param>
    /// <param name="unixExecuteBits">Unix execute flags (mask 0x49).</param>
    /// <param name="compression">Member compression for this file in a ZIP archive, overriding
    /// <see cref="ZipArchiveWriterOptions.Compression"/>. Other formats refuse it.</param>
    public static ArchiveWriteEntry File(string path, byte[] content, DateTimeOffset? lastWriteTime = null, int unixExecuteBits = 0,
        ArchiveCompression? compression = null) {
        ArgumentNullException.ThrowIfNull(content);
        return new ArchiveWriteEntry(path, false, content, null, lastWriteTime, unixExecuteBits, compression);
    }

    /// <summary>A file read from a stream that the writer opens when it reaches the entry and disposes afterwards.</summary>
    /// <param name="path">Relative member path.</param>
    /// <param name="openContent">Opens the file's content.</param>
    /// <param name="lastWriteTime">Modification time, unless the writer options fix one.</param>
    /// <param name="unixExecuteBits">Unix execute flags (mask 0x49).</param>
    /// <param name="compression">Member compression for this file in a ZIP archive, overriding
    /// <see cref="ZipArchiveWriterOptions.Compression"/>. Other formats refuse it.</param>
    public static ArchiveWriteEntry File(string path, Func<Stream> openContent, DateTimeOffset? lastWriteTime = null,
        int unixExecuteBits = 0, ArchiveCompression? compression = null) {
        ArgumentNullException.ThrowIfNull(openContent);
        return new ArchiveWriteEntry(path, false, null, openContent, lastWriteTime, unixExecuteBits, compression);
    }

    /// <summary>Lists a folder's files and subfolders, in ordinal path order, as entries to add to an archive. Files are
    /// opened when the writer reaches them. Symbolic links and reparse points are refused.</summary>
    /// <param name="sourceDirectory">The folder to archive. Its contents go under <paramref name="archiveDirectory"/>.</param>
    /// <param name="preserveFileTimes">Records each file's last write time. Off by default so that checkout and copy times
    /// do not change the archive bytes.</param>
    /// <param name="preserveUnixExecutePermissions">Records file execute bits on supported .NET Unix hosts.</param>
    /// <param name="archiveDirectory">A folder inside the archive to hold the contents, recorded as its own directory entry.
    /// Null puts the contents at the archive's top level.</param>
    /// <param name="cancellationToken">Cancels the folder walk.</param>
    public static IReadOnlyList<ArchiveWriteEntry> FromDirectory(string sourceDirectory, bool preserveFileTimes = false,
        bool preserveUnixExecutePermissions = false, string? archiveDirectory = null, CancellationToken cancellationToken = default) =>
        ArchiveWriteSource.FromDirectory(sourceDirectory, preserveFileTimes, preserveUnixExecutePermissions, archiveDirectory, cancellationToken);

    /// <summary>An explicit directory record.</summary>
    public static ArchiveWriteEntry Directory(string path, DateTimeOffset? lastWriteTime = null) =>
        new(path, true, null, null, lastWriteTime);

    /// <summary>Relative member path using '/' (or '\') separators. It must pass the same safety checks as extraction.</summary>
    public string Path { get; }
    /// <summary>Whether the entry is a directory record.</summary>
    public bool IsDirectory { get; }
    /// <summary>Entry modification time. Ignored when the writer options fix a timestamp.</summary>
    public DateTimeOffset? LastWriteTime { get; }

    /// <summary>Optional Unix execute flags (mask 0x49), preserved independently of reproducible read/write modes.</summary>
    public int UnixExecuteBits { get; }

    /// <summary>The ZIP member compression chosen for this file, or null for the writer's default.</summary>
    public ArchiveCompression? Compression { get; }

    internal Stream OpenContent() => _content != null ? new MemoryStream(_content, writable: false)
        : _open!() ?? throw new InvalidOperationException("The entry content factory returned null: " + Path);

    internal long? KnownLength => _content?.LongLength;

    /// <summary>The same entry with its content replaced, for staging content read ahead of the writer.</summary>
    internal ArchiveWriteEntry WithContent(Func<Stream> openContent) =>
        new(Path, IsDirectory, null, openContent, LastWriteTime, UnixExecuteBits, Compression);
}
