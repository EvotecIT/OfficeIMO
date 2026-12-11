namespace OfficeIMO.Archives;

/// <summary>Settings for <see cref="ArchiveWriter.Create(Stream, ArchiveFormat, ArchiveWriterOptions?, bool)"/>. The defaults
/// produce identical bytes for identical input on every platform and target framework. ZIP, 7z, cpio and ISO 9660 have
/// their own options classes for the settings only they use.</summary>
public class ArchiveWriterOptions {
    /// <summary>The smallest <see cref="VolumeSize"/>: 64 KiB.</summary>
    public const long MinimumVolumeSize = 64 * 1024;
    private ArchiveCompression? _cabCompression;
    private ArchiveCompressionLevel _compressionLevel;
    private long? _volumeSize;
    private int? _partSize;
    private int _maxDegreeOfParallelism = 1;

    /// <summary>Folder compression for CAB archives only. Null uses MSZIP for CAB and leaves other formats unchanged.</summary>
    public ArchiveCompression? CabCompression {
        get => _cabCompression;
        set => _cabCompression = value is null or ArchiveCompression.MsZip or ArchiveCompression.Lzx
            ? value : throw new ArgumentOutOfRangeException(nameof(value));
    }

    /// <summary>Encoder effort for compressed output. Defaults to <see cref="ArchiveCompressionLevel.Default"/>.</summary>
    /// <remarks>Used by ZIP Deflate, Zstandard and bzip2, TAR with gzip, Zstandard, LZ4 or bzip2 compression, and CAB MSZIP.</remarks>
    public ArchiveCompressionLevel CompressionLevel {
        get => _compressionLevel;
        set => _compressionLevel = ArchiveCompressionLevels.Validate(value);
    }

    /// <summary>The time written for every entry. When null, an entry's own time is used, and entries without one get
    /// the format's fixed default (1980-01-01 for ZIP and CAB, the Unix epoch for TAR and 7z).</summary>
    public DateTimeOffset? Timestamp { get; set; }
    /// <summary>When true and <see cref="Timestamp"/> is set, only entry times later than it are replaced, matching the
    /// reproducible-builds clamping convention. Entries without a time still get <see cref="Timestamp"/>.</summary>
    public bool ClampToTimestamp { get; set; }
    /// <summary>Maximum path segments per member. Defaults to 64, the extraction default.</summary>
    public int MaxPathDepth { get; set; } = 64;
    /// <summary>Maximum characters per member path. Defaults to 1024, the extraction default.</summary>
    public int MaxPathLength { get; set; } = 1024;

    /// <summary>Splits the archive into volumes of at most this many bytes, from <see cref="MinimumVolumeSize"/> up. Only
    /// <see cref="ArchiveWriter.Create(string, ArchiveFormat, ArchiveWriterOptions?)"/> writes volumes. A ZIP becomes a
    /// split ZIP: <c>name.z01</c>, <c>name.z02</c> and so on, with the given path as the last volume, which ZIP tools open
    /// as one archive. Every other format is cut into numbered byte slices, <c>name.001</c>, <c>name.002</c> and so on,
    /// which <see cref="ArchiveReader"/> and 7-Zip join. Null, the default, writes one file.</summary>
    public long? VolumeSize {
        get => _volumeSize;
        set {
            if (value < MinimumVolumeSize) throw new ArgumentOutOfRangeException(nameof(value), "Volumes hold at least 64 KiB.");
            _volumeSize = value;
        }
    }

    /// <summary>TAR wrapped in xz or Zstandard, and ZIP members compressed with either: encodes the data in independent parts of this many bytes, from 64 KiB to 1 GiB, so that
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

    /// <summary>Receives progress after each added entry.</summary>
    public IProgress<ArchiveProgress>? Progress { get; set; }

    /// <summary>Copies the shared settings into a format's own options.</summary>
    internal T CopySharedTo<T>(T target) where T : ArchiveWriterOptions {
        target.CabCompression = CabCompression;
        target.CompressionLevel = CompressionLevel;
        target.Timestamp = Timestamp;
        target.ClampToTimestamp = ClampToTimestamp;
        target.MaxPathDepth = MaxPathDepth;
        target.MaxPathLength = MaxPathLength;
        target.Progress = Progress;
        target.VolumeSize = VolumeSize;
        target.PartSize = PartSize;
        target.MaxDegreeOfParallelism = MaxDegreeOfParallelism;
        return target;
    }

    internal ArchivePartEncoding Parts => new(_partSize, _maxDegreeOfParallelism);

    internal DateTimeOffset? Resolve(DateTimeOffset? entryTime) {
        if (!Timestamp.HasValue) return entryTime;
        if (ClampToTimestamp && entryTime.HasValue && entryTime.Value <= Timestamp.Value) return entryTime;
        return Timestamp;
    }

    internal ArchivePaths CreatePaths() => new(new ArchiveLimits(new ArchiveExtractionOptions {
        MaxPathDepth = MaxPathDepth, MaxPathLength = MaxPathLength
    }), writing: true);
}
