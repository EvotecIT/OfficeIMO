namespace OfficeIMO.Archives;

/// <summary>One file, directory or link to write into an archive that supports that entry kind.</summary>
public sealed class ArchiveWriteEntry {
    /// <summary>Permission bits a regular file gets when the entry does not set <see cref="UnixMode"/> (rw-r--r--).</summary>
    internal const int DefaultFileMode = 0x1A4;
    /// <summary>Permission bits a directory gets when the entry does not set <see cref="UnixMode"/> (rwxr-xr-x).</summary>
    internal const int DefaultDirectoryMode = 0x1ED;
    /// <summary>Permission bits of a symbolic link (rwxrwxrwx), which Unix ignores.</summary>
    internal const int LinkMode = 0x1FF;

    private readonly byte[]? _content;
    private readonly Func<Stream>? _open;

    private ArchiveWriteEntry(string path, ArchiveEntryKind kind, byte[]? content, Func<Stream>? open, DateTimeOffset? lastWriteTime,
        int? unixMode = null, ArchiveCompression? compression = null, string? linkTarget = null) {
        ArgumentNullException.ThrowIfNull(path);
        if (unixMode is < 0 or > 0xFFF) throw new ArgumentOutOfRangeException(nameof(unixMode), "Unix permission bits range from 0 to octal 7777.");
        Path = path; Kind = kind; _content = content; _open = open; LastWriteTime = lastWriteTime;
        UnixMode = unixMode; Compression = compression; LinkTarget = linkTarget;
    }

    /// <summary>A file whose complete content is already in memory.</summary>
    /// <param name="path">Relative member path.</param>
    /// <param name="content">The file's bytes.</param>
    /// <param name="lastWriteTime">Modification time, unless the writer options fix one.</param>
    /// <param name="unixMode">Unix permission bits, from 0 to octal 7777 (setuid, setgid and sticky included). Null writes
    /// rw-r--r--.</param>
    /// <param name="compression">Member compression for this file in a ZIP archive, overriding
    /// <see cref="ZipArchiveWriterOptions.Compression"/>. Other formats refuse it.</param>
    public static ArchiveWriteEntry File(string path, byte[] content, DateTimeOffset? lastWriteTime = null, int? unixMode = null,
        ArchiveCompression? compression = null) {
        ArgumentNullException.ThrowIfNull(content);
        return new ArchiveWriteEntry(path, ArchiveEntryKind.File, content, null, lastWriteTime, unixMode, compression);
    }

    /// <summary>A file read from a stream that the writer opens when it reaches the entry and disposes afterwards.</summary>
    /// <param name="path">Relative member path.</param>
    /// <param name="openContent">Opens the file's content.</param>
    /// <param name="lastWriteTime">Modification time, unless the writer options fix one.</param>
    /// <param name="unixMode">Unix permission bits, from 0 to octal 7777 (setuid, setgid and sticky included). Null writes
    /// rw-r--r--.</param>
    /// <param name="compression">Member compression for this file in a ZIP archive, overriding
    /// <see cref="ZipArchiveWriterOptions.Compression"/>. Other formats refuse it.</param>
    public static ArchiveWriteEntry File(string path, Func<Stream> openContent, DateTimeOffset? lastWriteTime = null,
        int? unixMode = null, ArchiveCompression? compression = null) {
        ArgumentNullException.ThrowIfNull(openContent);
        return new ArchiveWriteEntry(path, ArchiveEntryKind.File, null, openContent, lastWriteTime, unixMode, compression);
    }

    /// <summary>A file read from disk when the writer reaches it, stored under its own name unless
    /// <paramref name="archivePath"/> names another.</summary>
    /// <param name="sourceFile">The file to archive.</param>
    /// <param name="preserveFileTimes">Records the file's last write time. Off by default so that checkout and copy times
    /// do not change the archive bytes. ZIP stores the local time that other programs show and the UTC time beside it, and CAB
    /// stores only the local time, so those bytes also depend on this computer's time zone.</param>
    /// <param name="preserveUnixPermissions">Records the file's Unix permission bits on supported .NET Unix hosts. Off by
    /// default, which writes rw-r--r--.</param>
    /// <param name="archivePath">The member path inside the archive. Null uses the file's name.</param>
    public static ArchiveWriteEntry FromFile(string sourceFile, bool preserveFileTimes = false, bool preserveUnixPermissions = false,
        string? archivePath = null) =>
        ArchiveWriteSource.FromFile(sourceFile, preserveFileTimes, preserveUnixPermissions, archivePath);

    /// <summary>Lists a folder's files and subfolders, in ordinal path order, as entries to add to an archive. Files are
    /// opened when the writer reaches them. Reparse points other than symbolic links are refused.</summary>
    /// <param name="sourceDirectory">The folder to archive. Its contents go under <paramref name="archiveDirectory"/>.</param>
    /// <param name="preserveFileTimes">Records each file's last write time. Off by default so that checkout and copy times
    /// do not change the archive bytes. See <see cref="FromFile"/> for how ZIP and CAB store it.</param>
    /// <param name="preserveUnixPermissions">Records each file's and folder's Unix permission bits on supported .NET Unix
    /// hosts, including <paramref name="sourceDirectory"/>'s own when <paramref name="archiveDirectory"/> records it. Off by
    /// default, which writes rw-r--r-- files and rwxr-xr-x folders.</param>
    /// <param name="archiveDirectory">A folder inside the archive to hold the contents, recorded as its own directory entry.
    /// Null puts the contents at the archive's top level.</param>
    /// <param name="storeSymbolicLinks">Records symbolic links as link entries with their target text, without following
    /// them. Off by default, which refuses folders that contain symbolic links. Needs .NET 6 or later.</param>
    /// <param name="cancellationToken">Cancels the folder walk.</param>
    public static IReadOnlyList<ArchiveWriteEntry> FromDirectory(string sourceDirectory, bool preserveFileTimes = false,
        bool preserveUnixPermissions = false, string? archiveDirectory = null, bool storeSymbolicLinks = false,
        CancellationToken cancellationToken = default) =>
        ArchiveWriteSource.FromDirectory(sourceDirectory, preserveFileTimes, preserveUnixPermissions, archiveDirectory,
            storeSymbolicLinks, cancellationToken);

    /// <summary>An explicit directory record.</summary>
    /// <param name="path">Relative member path.</param>
    /// <param name="lastWriteTime">Modification time, unless the writer options fix one.</param>
    /// <param name="unixMode">Unix permission bits, from 0 to octal 7777. Null writes rwxr-xr-x.</param>
    public static ArchiveWriteEntry Directory(string path, DateTimeOffset? lastWriteTime = null, int? unixMode = null) =>
        new(path, ArchiveEntryKind.Directory, null, null, lastWriteTime, unixMode);

    /// <summary>A symbolic link. The target is stored as written, relative to the link's folder or absolute, and is never
    /// followed while writing. TAR, ZIP, 7z, cpio and ISO 9660 (through Rock Ridge) store symbolic links.</summary>
    /// <param name="path">Relative member path of the link.</param>
    /// <param name="target">The link's target text, using '/' separators.</param>
    /// <param name="lastWriteTime">Modification time, unless the writer options fix one.</param>
    public static ArchiveWriteEntry SymbolicLink(string path, string target, DateTimeOffset? lastWriteTime = null) =>
        new(path, ArchiveEntryKind.SymbolicLink, null, null, lastWriteTime, null, null, ValidateTarget(target));

    /// <summary>A hard link to a file added earlier to the same archive. Only TAR stores hard links.</summary>
    /// <param name="path">Relative member path of the link.</param>
    /// <param name="target">The member path of the earlier file.</param>
    /// <param name="lastWriteTime">Modification time, unless the writer options fix one.</param>
    public static ArchiveWriteEntry HardLink(string path, string target, DateTimeOffset? lastWriteTime = null) =>
        new(path, ArchiveEntryKind.HardLink, null, null, lastWriteTime, null, null, ValidateTarget(target));

    /// <summary>Relative member path using '/' (or '\') separators. It must pass the same safety checks as extraction.</summary>
    public string Path { get; }
    /// <summary>Whether the entry is a file, directory, symbolic link or hard link.</summary>
    public ArchiveEntryKind Kind { get; }
    /// <summary>Whether the entry is a directory record.</summary>
    public bool IsDirectory => Kind == ArchiveEntryKind.Directory;
    /// <summary>Entry modification time. Ignored when the writer options fix a timestamp.</summary>
    public DateTimeOffset? LastWriteTime { get; }

    /// <summary>Unix permission bits (0 to octal 7777), or null for the writer's default: rw-r--r-- for files and rwxr-xr-x
    /// for directories. Formats without Unix modes refuse a set value.</summary>
    public int? UnixMode { get; }

    /// <summary>The target of a symbolic or hard link; null for files and directories.</summary>
    public string? LinkTarget { get; }

    /// <summary>The ZIP member compression chosen for this file, or null for the writer's default.</summary>
    public ArchiveCompression? Compression { get; }

    /// <summary>The permission bits to write for this entry.</summary>
    internal int Mode => Kind switch {
        ArchiveEntryKind.Directory => UnixMode ?? DefaultDirectoryMode,
        ArchiveEntryKind.SymbolicLink => LinkMode,
        _ => UnixMode ?? DefaultFileMode
    };

    internal bool IsLink => Kind is ArchiveEntryKind.SymbolicLink or ArchiveEntryKind.HardLink;

    internal Stream OpenContent() => _content != null ? new MemoryStream(_content, writable: false)
        : _open!() ?? throw new InvalidOperationException("The entry content factory returned null: " + Path);

    /// <summary>The content when the entry was made from memory; null when it is opened from a stream.</summary>
    internal byte[]? Content => _content;

    internal long? KnownLength => _content?.LongLength;

    /// <summary>The same entry with its content replaced, for staging content read ahead of the writer.</summary>
    internal ArchiveWriteEntry WithContent(Func<Stream> openContent) =>
        new(Path, Kind, null, openContent, LastWriteTime, UnixMode, Compression, LinkTarget) {
            TarExtensions = TarExtensions, IsKeptTarMember = IsKeptTarMember
        };

    /// <summary>Pax records a TAR member carried that only its producer interprets, written back as stored.</summary>
    internal byte[]? TarExtensions { get; private set; }

    /// <summary>Whether this entry repeats a member of an existing TAR, whose fraction of a second is kept too. New members
    /// store whole seconds, because the fraction takes a pax header of its own.</summary>
    internal bool IsKeptTarMember { get; private set; }

    internal ArchiveWriteEntry WithTarExtensions(byte[]? extensions) {
        TarExtensions = extensions;
        IsKeptTarMember = true;
        return this;
    }

    /// <summary>Refuses a link entry in a format that cannot store it.</summary>
    internal void ThrowIfLink(string format) {
        if (IsLink) throw new NotSupportedException(format + " cannot store " + (Kind == ArchiveEntryKind.SymbolicLink ? "symbolic" : "hard")
            + " links: " + Path);
    }

    private static string ValidateTarget(string target) {
        ArgumentNullException.ThrowIfNull(target);
        if (target.Length == 0 || target.IndexOf('\0') >= 0)
            throw new ArgumentException("A link target must be nonempty text without NUL characters.", nameof(target));
        return target;
    }
}
