namespace OfficeIMO.Archives;

/// <summary>Settings for <see cref="ArchiveWriter.Create(Stream, ArchiveFormat, ArchiveWriterOptions?)"/>. The defaults
/// produce identical bytes for identical input on every platform and target framework. ZIP, 7z, cpio and ISO 9660 have
/// their own options classes for the settings only they use.</summary>
/// <remarks>
/// The writer works on a copy that it validates once, when it is created. <see cref="OfficeOutputOptions.MaxOutputBytes"/> has no
/// limit by default, because an archive is as large as its content. An entry the format cannot store always throws, whatever
/// <see cref="OfficeOutputOptions.LossPolicy"/> says. <see cref="OfficeOutputOptions.Progress"/> reports after each added entry and
/// when the archive is finished. Archives hold no culture-dependent values, so <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public class ArchiveWriterOptions : OfficeOutputOptions {
    /// <summary>Creates writer options with the defaults.</summary>
    public ArchiveWriterOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = long.MaxValue;
    }

    /// <summary>The smallest <see cref="VolumeSize"/>: 64 KiB.</summary>
    public const long MinimumVolumeSize = 64 * 1024;

    /// <summary>Folder compression for CAB archives only. Null uses MSZIP for CAB and leaves other formats unchanged.</summary>
    public ArchiveCompression? CabCompression { get; set; }

    /// <summary>Encoder effort for compressed output. Defaults to <see cref="ArchiveCompressionLevel.Default"/>.</summary>
    /// <remarks>Used by ZIP Deflate, Zstandard and bzip2, TAR with gzip, Zstandard, LZ4 or bzip2 compression, and CAB MSZIP.</remarks>
    public ArchiveCompressionLevel CompressionLevel { get; set; }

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
    /// which <see cref="ArchiveReader"/> and 7-Zip join. Volumes never replace
    /// existing files, whatever <see cref="OfficeOutputOptions.FileConflict"/> says. Null, the default, writes one file.</summary>
    public long? VolumeSize { get; set; }

    /// <summary>TAR wrapped in xz or Zstandard, and ZIP members compressed with either: encodes the data in independent parts of this many bytes, from 64 KiB to 1 GiB, so that
    /// <see cref="MaxDegreeOfParallelism"/> threads can encode them at once. Null, the default, encodes the input as one
    /// part on the calling thread.</summary>
    /// <remarks>The output depends only on the input, the level and this size, never on the thread count, so it stays
    /// reproducible across machines. Each xz part is one Block that records its sizes, which also lets readers decode
    /// the parts independently. Zstandard parts are runs of blocks in one frame that never refer to an earlier part.
    /// Matches can't cross a part boundary, so smaller parts compress slightly worse. Memory grows with the thread count: up
    /// to that many parts are encoded while one more is filled, each with its input, encoded output and encoder.</remarks>
    public int? PartSize { get; set; }

    /// <summary>How many parts are encoded at once when <see cref="PartSize"/> splits xz or Zstandard output. Defaults to
    /// 1. It never changes the output bytes.</summary>
    public int MaxDegreeOfParallelism { get; set; } = 1;

    /// <summary>Keeps the destination stream open after the writer is disposed. Applies to
    /// <see cref="ArchiveWriter.Create(Stream, ArchiveFormat, ArchiveWriterOptions?)"/> only. Defaults to true; set it to false to hand the stream to the writer.</summary>
    public bool LeaveOpen { get; set; } = true;

    /// <summary>Creates an independent copy.</summary>
    public ArchiveWriterOptions Clone() => (ArchiveWriterOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() => CopySharedTo(new ArchiveWriterOptions());

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Archive");
        if (CabCompression is not (null or ArchiveCompression.MsZip or ArchiveCompression.Lzx))
            throw new ArgumentOutOfRangeException(nameof(CabCompression), "CAB archives use MSZIP or LZX compression.");
        ArchiveCompressionLevels.Validate(CompressionLevel);
        if (VolumeSize < MinimumVolumeSize) throw new ArgumentOutOfRangeException(nameof(VolumeSize), "Volumes hold at least 64 KiB.");
        ArchivePartEncoding.ValidatePartSize(PartSize);
        ArchivePartEncoding.ValidateParallelism(MaxDegreeOfParallelism);
        CreatePaths();
    }

    /// <summary>The validated copy one archive is written with.</summary>
    internal static ArchiveWriterOptions Snapshot(ArchiveWriterOptions? options) {
        ArchiveWriterOptions copy = options?.Clone() ?? new ArchiveWriterOptions();
        copy.Validate();
        return copy;
    }

    /// <summary>A copy that leaves the destination stream open, for writers the library disposes itself.</summary>
    internal static ArchiveWriterOptions LeavingOpen(ArchiveWriterOptions? options) {
        ArchiveWriterOptions copy = options?.Clone() ?? new ArchiveWriterOptions();
        copy.LeaveOpen = true;
        return copy;
    }

    /// <summary>Copies the shared settings into a format's own options.</summary>
    internal T CopySharedTo<T>(T target) where T : ArchiveWriterOptions {
        CopyOutputOptionsTo(target);
        target.CabCompression = CabCompression;
        target.CompressionLevel = CompressionLevel;
        target.Timestamp = Timestamp;
        target.ClampToTimestamp = ClampToTimestamp;
        target.MaxPathDepth = MaxPathDepth;
        target.MaxPathLength = MaxPathLength;
        target.VolumeSize = VolumeSize;
        target.PartSize = PartSize;
        target.MaxDegreeOfParallelism = MaxDegreeOfParallelism;
        target.LeaveOpen = LeaveOpen;
        return target;
    }

    internal ArchivePartEncoding Parts => new(PartSize, MaxDegreeOfParallelism);

    internal DateTimeOffset? Resolve(DateTimeOffset? entryTime) {
        if (!Timestamp.HasValue) return entryTime;
        if (ClampToTimestamp && entryTime.HasValue && entryTime.Value <= Timestamp.Value) return entryTime;
        return Timestamp;
    }

    internal ArchivePaths CreatePaths() => new(new ArchiveLimits(new ArchiveExtractionOptions {
        MaxPathDepth = MaxPathDepth, MaxPathLength = MaxPathLength
    }), writing: true);
}
