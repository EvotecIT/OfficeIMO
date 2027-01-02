namespace OfficeIMO.Archives;

/// <summary>Why a member cannot be read, was skipped, or why a traversal stopped.</summary>
public sealed class ArchiveDiagnostic : IOfficeDiagnostic {
    internal ArchiveDiagnostic(string code, string message, OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Warning, string? entryPath = null) {
        Code = code; Message = message; Severity = severity; EntryPath = entryPath;
    }
    /// <inheritdoc />
    public string Code { get; }
    /// <summary><see cref="OfficeDiagnosticSeverity.Error"/> when the archive is damaged at this member, otherwise
    /// <see cref="OfficeDiagnosticSeverity.Warning"/>.</summary>
    public OfficeDiagnosticSeverity Severity { get; }
    /// <inheritdoc />
    public string Message { get; }
    /// <summary><see cref="ArchiveEntry.Path"/> of the member concerned, or null when the diagnostic is about the whole archive.</summary>
    public string? EntryPath { get; internal set; }
}

/// <summary>One authored archive member, MSI File row or compressed-stream payload. Names and aliases are never coalesced.</summary>
public sealed class ArchiveEntry {
    // Few members have these, and an inventory can hold hundreds of thousands of entries.
    private readonly FolderMetadata? _folder;
    private RareMetadata? _rare;

    internal ArchiveEntry(int ordinal, string rawName, string? rawFileName, string? authoredPath,
        long length, string? cabinetName, int? cabinetOrdinal, int? sequence,
        ArchiveCompression compression, ushort? rawCompression, int? folderOrdinal,
        long? folderCompressedBytes, long? folderExpandedBytes, int? folderFrameCount, int? folderChecksumFrameCount,
        ArchiveDiagnostic? diagnostic, bool isDirectory = false, long? compressedLength = null, DateTimeOffset? lastWriteTime = null,
        ArchiveEntryKind kind = ArchiveEntryKind.File, string? linkTarget = null, int? unixMode = null, int? rar5SolidGroupOrdinal = null) {
        Kind = isDirectory ? ArchiveEntryKind.Directory : kind;
        LinkTarget = linkTarget; UnixMode = unixMode;
        Rar5SolidGroupOrdinal = rar5SolidGroupOrdinal;
        CompressedLength = compressedLength; LastWriteTime = lastWriteTime;
        Ordinal = ordinal; RawName = rawName; RawFileName = rawFileName; AuthoredPath = authoredPath;
        Length = length;
        Compression = compression; RawCompression = rawCompression; Diagnostic = diagnostic;
        if (cabinetName != null || cabinetOrdinal != null || sequence != null || folderOrdinal != null || folderCompressedBytes != null
            || folderExpandedBytes != null || folderFrameCount != null || folderChecksumFrameCount != null) {
            _folder = new FolderMetadata {
                CabinetName = cabinetName, CabinetOrdinal = cabinetOrdinal, Sequence = sequence, FolderOrdinal = folderOrdinal,
                FolderCompressedBytes = folderCompressedBytes, FolderExpandedBytes = folderExpandedBytes,
                FolderFrameCount = folderFrameCount, FolderChecksumFrameCount = folderChecksumFrameCount
            };
        }
        string path = OfficeIMO.Core.Internal.OfficeArchiveSafety.NormalizeEntryName(authoredPath ?? rawName), plain = ArchivePaths.WithoutDotSegments(path);
        // A record for the archive's root keeps the "." it was written with.
        Path = plain.Length == 0 ? path : plain;
        if (diagnostic != null) diagnostic.EntryPath = Path;
    }
    /// <summary>Member path with forward slashes and without "." segments, taken from the authored path or raw name.
    /// In some formats, such as ZIP, a folder's path ends in a slash; <see cref="IsDirectory"/> tells folders apart in all of them.
    /// The path is not validated: extraction and traversal reject unsafe paths.</summary>
    public string Path { get; }
    /// <summary>Whether the ZIP name has an unknown encoding and is shown in code page 437.</summary>
    internal bool HasProvisionalName { get; init; }
    /// <summary>Kind of the authored member.</summary>
    public ArchiveEntryKind Kind { get; }
    /// <summary>Whether the record declares a directory.</summary>
    public bool IsDirectory => Kind == ArchiveEntryKind.Directory;
    /// <summary>Declared target of a link, when present. Inspection never resolves it.</summary>
    public string? LinkTarget { get; }
    /// <summary>Unix permission bits carried by the member, when available.</summary>
    public int? UnixMode { get; }
    /// <summary>Declared packed member bytes, when known independently of a containing folder.</summary>
    public long? CompressedLength { get; }
    /// <summary>Modification time, or null when the member has none or an invalid one.</summary>
    /// <remarks>ZIP, CAB and legacy RAR store the local time of the computer that wrote them, to two seconds and without its
    /// zone. It is read in this computer's zone and has that offset. A ZIP member that also stores its UTC time uses that
    /// instead. ISO 9660 and UDF store an offset with each time, which is kept, and the other formats store UTC. Use
    /// <see cref="System.DateTimeOffset.UtcDateTime"/> to compare times.</remarks>
    public System.DateTimeOffset? LastWriteTime { get; }
    /// <summary>Zero-based ZIP central-directory, CAB CFFILE order or MSI File-table row order, used by OpenRead.</summary>
    public int Ordinal { get; }
    /// <summary>Exact decoded ZIP/CAB member name or MSI File identifier, without path normalization.</summary>
    public string RawName { get; }
    /// <summary>Exact MSI FileName field, including any authored short/long name pair; null for ZIP/CAB.</summary>
    public string? RawFileName { get; }
    /// <summary>Raw decoded ZIP path or assembled authored MSI target path, without evaluating installation properties or conditions; null for CAB.</summary>
    public string? AuthoredPath { get; }
    /// <summary>Complete declared member size. It is verified again before a member stream is returned.</summary>
    public long Length { get; }
    /// <summary>Exact MSI Media cabinet reference, including '#' for embedded cabinets; null for a standalone CAB.</summary>
    public string? CabinetName => _folder?.CabinetName;
    /// <summary>Source CFFILE ordinal within one cabinet or logical origin ordinal within a cabinet set.
    /// Null for formats without a cabinet member and MSI entries without a supported embedded source.</summary>
    public int? CabinetOrdinal => _folder?.CabinetOrdinal;
    /// <summary>Authored MSI File.Sequence; null for ZIP/CAB.</summary>
    public int? Sequence => _folder?.Sequence;
    /// <summary>Declared member or containing folder compression.</summary>
    public ArchiveCompression Compression { get; }
    /// <summary>Raw CAB typeCompress field including codec parameters, or ZIP or RAR compression method; null when absent.</summary>
    public ushort? RawCompression { get; }
    /// <summary>Zero-based folder ordinal in the source cabinet or logical folder ordinal in a cabinet set.</summary>
    public int? FolderOrdinal => _folder?.FolderOrdinal;
    /// <summary>Source ordinal of the shared RAR5 solid group's first member, including for the first member itself.
    /// Null for independent members and other formats.</summary>
    public int? Rar5SolidGroupOrdinal { get; }
    /// <summary>Aggregate compressed CFDATA payload bytes for the shared folder, not a per-file compressed size.</summary>
    public long? FolderCompressedBytes => _folder?.FolderCompressedBytes;
    /// <summary>Aggregate declared expansion of the shared folder, including gaps and other members.</summary>
    public long? FolderExpandedBytes => _folder?.FolderExpandedBytes;
    /// <summary>Number of logical CFDATA decoder frames in the complete containing folder.</summary>
    public int? FolderFrameCount => _folder?.FolderFrameCount;
    /// <summary>Number of logical frames with at least one nonzero physical CAB checksum declaration.
    /// A successful read verifies all declared checksums on the frame pieces. These are corruption checks.</summary>
    public int? FolderChecksumFrameCount => _folder?.FolderChecksumFrameCount;
    /// <summary>Creation time carried by the member, when the format records one.</summary>
    public DateTimeOffset? CreationTime {
        get => _rare?.CreationTime;
        internal set { if (value != null || _rare != null) (_rare ??= new RareMetadata()).CreationTime = value; }
    }
    /// <summary>Last access time carried by the member, when the format records one.</summary>
    public DateTimeOffset? LastAccessTime {
        get => _rare?.LastAccessTime;
        internal set { if (value != null || _rare != null) (_rare ??= new RareMetadata()).LastAccessTime = value; }
    }
    /// <summary>Owner and group recorded in the archive. Extraction never applies ownership.</summary>
    public ArchiveOwner? Owner { get; internal set; }
    /// <summary>Whether this record is data associated with another file: an ISO 9660 associated file, a WIM named stream,
    /// whose path is <c>file:stream</c>, or the <c>._name</c> file that holds the extended attributes of a file in a macOS installer package or of the archived folder itself in a macOS TAR. Extraction leaves it out; read it by ordinal.</summary>
    public bool IsAssociatedFile { get; internal set; }
    /// <summary>POSIX link count from a Rock Ridge PX record, when present.</summary>
    public uint? UnixLinkCount {
        get => _rare?.UnixLinkCount;
        internal set { if (value != null || _rare != null) (_rare ??= new RareMetadata()).UnixLinkCount = value; }
    }
    /// <summary>Raw POSIX device number from a Rock Ridge PN record, when present.</summary>
    public ulong? UnixDeviceNumber {
        get => _rare?.UnixDeviceNumber;
        internal set { if (value != null || _rare != null) (_rare ??= new RareMetadata()).UnixDeviceNumber = value; }
    }
    /// <summary>Last attribute change time carried by the member, when present.</summary>
    public DateTimeOffset? LastAttributeChangeTime {
        get => _rare?.LastAttributeChangeTime;
        internal set { if (value != null || _rare != null) (_rare ??= new RareMetadata()).LastAttributeChangeTime = value; }
    }
    /// <summary>Last backup time carried by the member, when present.</summary>
    public DateTimeOffset? LastBackupTime {
        get => _rare?.LastBackupTime;
        internal set { if (value != null || _rare != null) (_rare ??= new RareMetadata()).LastBackupTime = value; }
    }
    /// <summary>Expiration time carried by the member, when present.</summary>
    public DateTimeOffset? ExpirationTime {
        get => _rare?.ExpirationTime;
        internal set { if (value != null || _rare != null) (_rare ??= new RareMetadata()).ExpirationTime = value; }
    }
    /// <summary>Effective time carried by the member, when present.</summary>
    public DateTimeOffset? EffectiveTime {
        get => _rare?.EffectiveTime;
        internal set { if (value != null || _rare != null) (_rare ??= new RareMetadata()).EffectiveTime = value; }
    }
    /// <summary>Kind of authored link or redirection, when the member is one. Extraction creates links only when
    /// <see cref="ArchiveExtractionOptions.Links"/> is <see cref="ArchiveExtractionLink.Create"/>.</summary>
    public ArchiveLinkKind? LinkKind {
        get => _rare?.LinkKind;
        internal set { if (value != null || _rare != null) (_rare ??= new RareMetadata()).LinkKind = value; }
    }
    /// <summary>Whether the authored link target is declared as a directory.</summary>
    public bool LinkTargetIsDirectory { get; internal set; }
    /// <summary>Declared decoder dictionary size in bytes, when the format records one per member.</summary>
    public long? DictionarySize {
        get => _rare?.DictionarySize;
        internal set { if (value != null || _rare != null) (_rare ??= new RareMetadata()).DictionarySize = value; }
    }
    /// <summary>True when the declared source and codec can be read. Checksums and decoded integrity are verified by OpenRead.</summary>
    public bool CanRead => Diagnostic == null;
    /// <summary>The reason the member cannot be read through this managed inspection profile.</summary>
    public ArchiveDiagnostic? Diagnostic { get; }

    private sealed class FolderMetadata {
        internal string? CabinetName;
        internal int? CabinetOrdinal;
        internal int? Sequence;
        internal int? FolderOrdinal;
        internal long? FolderCompressedBytes;
        internal long? FolderExpandedBytes;
        internal int? FolderFrameCount;
        internal int? FolderChecksumFrameCount;
    }

    private sealed class RareMetadata {
        internal DateTimeOffset? CreationTime;
        internal DateTimeOffset? LastAccessTime;
        internal DateTimeOffset? LastAttributeChangeTime;
        internal DateTimeOffset? LastBackupTime;
        internal DateTimeOffset? ExpirationTime;
        internal DateTimeOffset? EffectiveTime;
        internal uint? UnixLinkCount;
        internal ulong? UnixDeviceNumber;
        internal ArchiveLinkKind? LinkKind;
        internal long? DictionarySize;
    }
}

/// <summary>Owner and group recorded for an archive member.</summary>
public sealed class ArchiveOwner {
    internal ArchiveOwner(string? userName, string? groupName, ulong? userId, ulong? groupId) {
        UserName = userName; GroupName = groupName; UserId = userId; GroupId = groupId;
    }
    /// <summary>Recorded user name, decoded as UTF-8.</summary>
    public string? UserName { get; }
    /// <summary>Recorded group name, decoded as UTF-8.</summary>
    public string? GroupName { get; }
    /// <summary>Recorded numeric user id.</summary>
    public ulong? UserId { get; }
    /// <summary>Recorded numeric group id.</summary>
    public ulong? GroupId { get; }
}

/// <summary>The kinds of link or redirection an archive member can declare.</summary>
public enum ArchiveLinkKind {
    /// <summary>A Unix symbolic link.</summary>
    SymbolicLink,
    /// <summary>A Windows symbolic link.</summary>
    WindowsSymbolicLink,
    /// <summary>A Windows directory junction.</summary>
    WindowsJunction,
    /// <summary>A hard link to another member.</summary>
    HardLink,
    /// <summary>A file whose data is stored under another member name.</summary>
    FileCopy
}

/// <summary>One inert raw stream in an ordinary MSI compound database, including metadata, Binary content and cabinets.</summary>
public sealed class ArchiveStorageStream {
    internal ArchiveStorageStream(int ordinal, int directoryOrder, string rawName, long length) {
        Ordinal = ordinal; DirectoryOrder = directoryOrder; RawName = rawName; Length = length;
    }
    /// <summary>Zero-based index in StorageStreams, used by OpenStorageStream.</summary>
    public int Ordinal { get; }
    /// <summary>Source compound directory traversal order.</summary>
    public int DirectoryOrder { get; }
    /// <summary>Exact compound stream name, retaining MSI's encoded stream-name characters.</summary>
    public string RawName { get; }
    /// <summary>Declared complete raw stream size.</summary>
    public long Length { get; }
}
