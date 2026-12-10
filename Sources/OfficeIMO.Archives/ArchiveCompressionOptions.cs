namespace OfficeIMO.Archives;

/// <summary>Settings for <see cref="ArchiveCodec.Compress(Stream, Stream, ArchiveCompression, ArchiveCompressionOptions?, CancellationToken)"/>
/// and <see cref="ArchiveCodec.CreateCompressionStream"/>. The defaults give the same bytes for the same input on every
/// platform and target framework.</summary>
public sealed class ArchiveCompressionOptions {
    private ArchiveCompressionLevel _compressionLevel;

    /// <summary>Encoder effort. Defaults to <see cref="ArchiveCompressionLevel.Default"/>.</summary>
    public ArchiveCompressionLevel CompressionLevel {
        get => _compressionLevel;
        set => _compressionLevel = ArchiveCompressionLevels.Validate(value);
    }

    /// <summary>gzip only: the original file name (FNAME), stored as ISO-8859-1. Omitted by default.</summary>
    public string? FileName { get; set; }

    /// <summary>gzip only: the modification time (MTIME). Defaults to zero, which RFC 1952 defines as "no time stamp",
    /// so the output depends only on the content.</summary>
    public DateTimeOffset? ModificationTime { get; set; }

    /// <summary>Receives the uncompressed byte count as input is read.</summary>
    public IProgress<ArchiveProgress>? Progress { get; set; }
}
