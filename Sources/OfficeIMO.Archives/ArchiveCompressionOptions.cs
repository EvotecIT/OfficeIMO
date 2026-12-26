namespace OfficeIMO.Archives;

/// <summary>Settings for <see cref="ArchiveCodec.Compress(Stream, Stream, ArchiveCompression, ArchiveCompressionOptions?, CancellationToken)"/>
/// and <see cref="ArchiveCodec.CreateCompressionStream"/>. The defaults give the same bytes for the same input on every
/// platform and target framework.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ArchiveCompressionOptions {
    private ArchiveCompressionLevel _compressionLevel;
    private int? _partSize;
    private int _maxDegreeOfParallelism = 1;
    private bool _zstandardSeekTable;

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

    /// <summary>Zstandard only: writes each part as its own frame and appends a seek table, as the Zstandard seekable
    /// format describes, so a reader can decompress a range by decoding only the frames that hold it. Requires
    /// <see cref="PartSize"/>. Off by default.</summary>
    /// <remarks>The seek table sits in a skippable frame, so decoders that don't use it and read every frame still decode
    /// the whole stream (one that stops after the first frame returns only the first part), while readers that do skip the frames before a range and decode each frame it touches in full. Each
    /// entry records the frame's compressed and decompressed sizes and the low 32 bits of the XXH64 of its content.
    /// A frame header and checksum per part add about 13 bytes each, and the table 12 bytes per part plus 17.
    /// <see cref="ArchiveReader.OpenRead(int, CancellationToken)"/> uses the table to return a seekable stream for a single compressed file.</remarks>
    public bool ZstandardSeekTable {
        get => _zstandardSeekTable;
        set => _zstandardSeekTable = value;
    }

    /// <summary>Zstandard only: compresses against this dictionary, such as one from <see cref="ZstandardDictionary.Train"/>
    /// or <c>zstd --train</c>, so small inputs that resemble the dictionary's samples compress far better. The frame
    /// records the dictionary ID, and readers need the same dictionary to decompress it. Can't be combined with
    /// <see cref="PartSize"/>. Null, the default, compresses without one.</summary>
    public ZstandardDictionary? ZstandardDictionary { get; set; }

    /// <summary>Receives the uncompressed byte count as input is read.</summary>
    public IProgress<ArchiveProgress>? Progress { get; set; }

    /// <summary>Keeps the destination open when the stream from <see cref="ArchiveCodec.CreateCompressionStream"/> is
    /// disposed. Defaults to true; set it to false to hand the destination to the compression stream.</summary>
    public bool LeaveOpen { get; set; } = true;

    internal ArchivePartEncoding Parts => new(_partSize, _maxDegreeOfParallelism, _zstandardSeekTable);

    /// <summary>Rejects settings that the selected method can't honour.</summary>
    internal void Check(ArchiveCompression method) {
        if (!_zstandardSeekTable) return;
        if (method != ArchiveCompression.Zstandard)
            throw new ArgumentException("A seek table applies to Zstandard output only.", "options");
        if (_partSize == null)
            throw new ArgumentException("A Zstandard seek table needs PartSize, which sets the bytes per frame.", "options");
    }

    /// <summary>The dictionary for <paramref name="method"/>, after checking it applies.</summary>
    internal Compression.ZstandardDictionaryData? DictionaryFor(ArchiveCompression method) {
        if (ZstandardDictionary == null) return null;
        if (method != ArchiveCompression.Zstandard)
            throw new ArgumentException("A Zstandard dictionary applies to Zstandard output only.", "options");
        if (_partSize != null) throw new ArgumentException("A Zstandard dictionary can't be combined with PartSize.", "options");
        return ZstandardDictionary.Data;
    }
}
