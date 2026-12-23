namespace OfficeIMO.Archives;

/// <summary>A passive inventory diagnostic. Inventory support does not verify payload integrity.</summary>
public sealed class ArchiveInspectionDiagnostic {
    internal ArchiveInspectionDiagnostic(string code, string message) { Code = code; Message = message; }
    /// <summary>Stable diagnostic identifier.</summary>
    public string Code { get; }
    /// <summary>The unsupported feature or consistency issue.</summary>
    public string Message { get; }
}

/// <summary>One authored archive member, MSI File row or compressed-stream payload. Names and aliases are never coalesced.</summary>
public sealed class ArchiveEntry {
    internal ArchiveEntry(int ordinal, string rawName, string? rawFileName, string? authoredPath,
        long length, string? cabinetName, int? cabinetOrdinal, int? sequence,
        ArchiveCompression compression, ushort? rawCompression, int? folderOrdinal,
        long? folderCompressedBytes, long? folderExpandedBytes, int? folderFrameCount, int? folderChecksumFrameCount,
        ArchiveInspectionDiagnostic? diagnostic, bool isDirectory = false, long? compressedLength = null, DateTimeOffset? lastWriteTime = null,
        ArchiveEntryKind kind = ArchiveEntryKind.File, string? linkTarget = null, int? unixMode = null, int? rar5SolidGroupOrdinal = null) {
        Kind = isDirectory ? ArchiveEntryKind.Directory : kind;
        LinkTarget = linkTarget; UnixMode = unixMode;
        Rar5SolidGroupOrdinal = rar5SolidGroupOrdinal;
        CompressedLength = compressedLength; LastWriteTime = lastWriteTime;
        Ordinal = ordinal; RawName = rawName; RawFileName = rawFileName; AuthoredPath = authoredPath;
        Length = length; CabinetName = cabinetName; CabinetOrdinal = cabinetOrdinal; Sequence = sequence;
        Compression = compression; RawCompression = rawCompression; FolderOrdinal = folderOrdinal;
        FolderCompressedBytes = folderCompressedBytes; FolderExpandedBytes = folderExpandedBytes; Diagnostic = diagnostic;
        FolderFrameCount = folderFrameCount; FolderChecksumFrameCount = folderChecksumFrameCount;
        Path = OfficeIMO.Core.Internal.OfficeArchiveSafety.NormalizeEntryName(authoredPath ?? rawName);
    }
    /// <summary>Member path with forward slashes and without leading "./" segments, taken from the authored path or raw name.
    /// Directory paths keep their trailing slash. The path is not validated: extraction and traversal reject unsafe paths.</summary>
    public string Path { get; }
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
    /// <summary>ZIP DOS timestamp interpreted with zero offset, without claiming the producer timezone; null when invalid or absent.</summary>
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
    public string? CabinetName { get; }
    /// <summary>Source CFFILE ordinal within one cabinet or logical origin ordinal within a cabinet set.
    /// Null for formats without a cabinet member and MSI entries without a supported embedded source.</summary>
    public int? CabinetOrdinal { get; }
    /// <summary>Authored MSI File.Sequence; null for ZIP/CAB.</summary>
    public int? Sequence { get; }
    /// <summary>Declared member or containing folder compression.</summary>
    public ArchiveCompression Compression { get; }
    /// <summary>Raw CAB typeCompress field including codec parameters, or ZIP or RAR compression method; null when absent.</summary>
    public ushort? RawCompression { get; }
    /// <summary>Zero-based folder ordinal in the source cabinet or logical folder ordinal in a cabinet set.</summary>
    public int? FolderOrdinal { get; }
    /// <summary>Source ordinal of the shared RAR5 solid group's first member, including for the first member itself.
    /// Null for independent members and other formats.</summary>
    public int? Rar5SolidGroupOrdinal { get; }
    /// <summary>Aggregate compressed CFDATA payload bytes for the shared folder, not a per-file compressed size.</summary>
    public long? FolderCompressedBytes { get; }
    /// <summary>Aggregate declared expansion of the shared folder, including gaps and other members.</summary>
    public long? FolderExpandedBytes { get; }
    /// <summary>Number of logical CFDATA decoder frames in the complete containing folder.</summary>
    public int? FolderFrameCount { get; }
    /// <summary>Number of logical frames with at least one nonzero physical CAB checksum declaration.
    /// A successful read verifies all declared checksums on the frame pieces. These are corruption checks.</summary>
    public int? FolderChecksumFrameCount { get; }
    /// <summary>Creation time carried by the member, when the format records one.</summary>
    public DateTimeOffset? CreationTime { get; internal set; }
    /// <summary>Last access time carried by the member, when the format records one.</summary>
    public DateTimeOffset? LastAccessTime { get; internal set; }
    /// <summary>Owner and group recorded in the archive. Extraction never applies ownership.</summary>
    public ArchiveOwner? Owner { get; internal set; }
    /// <summary>Whether this record is data associated with another file: an ISO 9660 associated file, a WIM named stream,
    /// whose path is <c>file:stream</c>, or the <c>._name</c> file that holds the extended attributes of a file in a macOS installer package. Extraction leaves it out; read it by ordinal.</summary>
    public bool IsAssociatedFile { get; internal set; }
    /// <summary>POSIX link count from a Rock Ridge PX record, when present.</summary>
    public uint? UnixLinkCount { get; internal set; }
    /// <summary>Raw POSIX device number from a Rock Ridge PN record, when present.</summary>
    public ulong? UnixDeviceNumber { get; internal set; }
    /// <summary>Last attribute change time carried by the member, when present.</summary>
    public DateTimeOffset? LastAttributeChangeTime { get; internal set; }
    /// <summary>Last backup time carried by the member, when present.</summary>
    public DateTimeOffset? LastBackupTime { get; internal set; }
    /// <summary>Expiration time carried by the member, when present.</summary>
    public DateTimeOffset? ExpirationTime { get; internal set; }
    /// <summary>Effective time carried by the member, when present.</summary>
    public DateTimeOffset? EffectiveTime { get; internal set; }
    /// <summary>Kind of authored link or redirection, when the member is one. Extraction never creates or follows links.</summary>
    public ArchiveLinkKind? LinkKind { get; internal set; }
    /// <summary>Whether the authored link target is declared as a directory.</summary>
    public bool LinkTargetIsDirectory { get; internal set; }
    /// <summary>Declared decoder dictionary size in bytes, when the format records one per member.</summary>
    public long? DictionarySize { get; internal set; }
    /// <summary>True when the declared source and codec can be read. Checksums and decoded integrity are verified by OpenRead.</summary>
    public bool CanRead => Diagnostic == null;
    /// <summary>The reason the member cannot be read through this managed inspection profile.</summary>
    public ArchiveInspectionDiagnostic? Diagnostic { get; }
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
