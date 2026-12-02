namespace OfficeIMO.Archives;

/// <summary>The declared archive member or containing folder compression, without implying that its payload has been decoded.</summary>
public enum ArchiveCompression {
    /// <summary>No CAB folder compression applies, for example for external MSI source files.</summary>
    None,
    /// <summary>Stored, uncompressed member or folder bytes.</summary>
    Store,
    /// <summary>MSZIP compressed CAB folder bytes.</summary>
    MsZip,
    /// <summary>LZX compressed CAB folder bytes.</summary>
    Lzx,
    /// <summary>Quantum compression, which is inventoried but cannot be decoded.</summary>
    Quantum,
    /// <summary>An unrecognized or unsupported compression method.</summary>
    Unknown,
    /// <summary>Raw Deflate compression, including ZIP method 8 and 7z Deflate.</summary>
    Deflate,
    /// <summary>LZMA1 compression, including 7z, ZIP method 14 and LZMA-alone.</summary>
    Lzma,
    /// <summary>7z LZMA2 compression.</summary>
    Lzma2,
    /// <summary>ZIP Zstandard compression (method 93).</summary>
    Zstandard,
    /// <summary>RAR5 member compression using the supported managed decoder profile.</summary>
    Rar5,
    /// <summary>bzip2 compression, including ZIP method 12 and 7z BZip2.</summary>
    BZip2,
    /// <summary>Deflate64 compression with a 64 KiB history.</summary>
    Deflate64,
    /// <summary>A 7z BCJ2 folder combines four lanes with optional upstream compression.</summary>
    Bcj2,
    /// <summary>ZIP XZ compression (method 95).</summary>
    Xz,
    /// <summary>Legacy RAR version 29, method 0x33, using a supported single-block literal-only profile.</summary>
    RarLegacy
}

/// <summary>A passive inventory diagnostic. Inventory support does not verify payload integrity.</summary>
public sealed class ArchiveInspectionDiagnostic {
    internal ArchiveInspectionDiagnostic(string code, string message) { Code = code; Message = message; }
    /// <summary>Stable diagnostic identifier.</summary>
    public string Code { get; }
    /// <summary>The unsupported feature or consistency issue.</summary>
    public string Message { get; }
}

/// <summary>One authored ZIP/CAB record or MSI File row. Names and aliases are never coalesced.</summary>
public sealed class ArchiveInspectionEntry {
    internal ArchiveInspectionEntry(int ordinal, string rawName, string? rawFileName, string? authoredPath,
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
    }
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
    /// <summary>True when the declared source and codec can be read. Checksums and decoded integrity are verified by OpenRead.</summary>
    public bool CanRead => Diagnostic == null;
    /// <summary>The reason the member cannot be read through this managed inspection profile.</summary>
    public ArchiveInspectionDiagnostic? Diagnostic { get; }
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
