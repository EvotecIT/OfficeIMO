namespace OfficeIMO.Archives;

/// <summary>The outcome of decompressing one stream.</summary>
public sealed class ArchiveDecompressionResult {
    internal ArchiveDecompressionResult(ArchiveCompression method, long length, long memberCount = 1, long skippableFrameCount = 0,
        int blockCount = 0, XzCheck? check = null, string? fileName = null, DateTimeOffset? modificationTime = null) {
        Method = method; Length = length; MemberCount = memberCount; SkippableFrameCount = skippableFrameCount;
        BlockCount = blockCount; Check = check; FileName = fileName; ModificationTime = modificationTime;
    }

    /// <summary>The stream's compression, as named or detected.</summary>
    public ArchiveCompression Method { get; }
    /// <summary>Decompressed bytes written to the destination.</summary>
    public long Length { get; }
    /// <summary>Concatenated gzip or lzip members, xz streams, or Zstandard or LZ4 frames decoded. One for the other methods.</summary>
    public long MemberCount { get; }
    /// <summary>Zstandard or LZ4 skippable frames passed over without interpretation.</summary>
    public long SkippableFrameCount { get; }
    /// <summary>xz blocks decoded across all streams; zero for the other methods.</summary>
    public int BlockCount { get; }
    /// <summary>The integrity check an xz stream declared, or null for the other methods.</summary>
    public XzCheck? Check { get; }
    /// <summary>The first gzip member's FNAME field, read as UTF-8 when it is valid UTF-8 and as Latin-1 otherwise, or null.</summary>
    public string? FileName { get; }
    /// <summary>The first gzip member's MTIME field, or null when it is zero.</summary>
    public DateTimeOffset? ModificationTime { get; }
}
