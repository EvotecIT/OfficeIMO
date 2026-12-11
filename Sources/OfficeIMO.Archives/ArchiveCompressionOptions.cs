namespace OfficeIMO.Archives;

/// <summary>Settings for <see cref="ArchiveCodec.Compress(Stream, Stream, ArchiveCompression, ArchiveCompressionOptions?, CancellationToken)"/>
/// and <see cref="ArchiveCodec.CreateCompressionStream"/>. The defaults give the same bytes for the same input on every
/// platform and target framework.</summary>
public sealed class ArchiveCompressionOptions {
    private ArchiveCompressionLevel _compressionLevel;
    private int? _partSize;
    private int _maxDegreeOfParallelism = 1;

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

    /// <summary>xz and Zstandard: encodes the input in independent parts of this many bytes, from 64 KiB to 1 GiB, so that
    /// <see cref="MaxDegreeOfParallelism"/> threads can encode them at once. Null, the default, encodes the input as one
    /// part on the calling thread.</summary>
    /// <remarks>The output depends only on the input, the level and this size, never on the thread count, so it stays
    /// reproducible across machines. Each xz part is one Block that records its sizes, which also lets readers decode
    /// the parts independently. Zstandard parts are runs of blocks in one frame that never refer to an earlier part.
    /// Matches can't cross a part boundary, so smaller parts compress slightly worse. Memory grows with the thread count: up
    /// to that many parts are encoded while one more is filled, each with its input, encoded output and encoder.</remarks>
    public int? PartSize {
        get => _partSize;
        set => _partSize = ArchivePartEncoding.ValidatePartSize(value);
    }

    /// <summary>How many parts are encoded at once when <see cref="PartSize"/> splits xz or Zstandard output. Defaults to
    /// 1. It never changes the output bytes.</summary>
    public int MaxDegreeOfParallelism {
        get => _maxDegreeOfParallelism;
        set => _maxDegreeOfParallelism = ArchivePartEncoding.ValidateParallelism(value);
    }

    /// <summary>Receives the uncompressed byte count as input is read.</summary>
    public IProgress<ArchiveProgress>? Progress { get; set; }

    internal ArchivePartEncoding Parts => new(_partSize, _maxDegreeOfParallelism);
}
