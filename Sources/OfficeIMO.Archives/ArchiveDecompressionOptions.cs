namespace OfficeIMO.Archives;

/// <summary>Settings and finite limits for <see cref="ArchiveCodec.Decompress(Stream, Stream, ArchiveDecompressionOptions?, CancellationToken)"/>:
/// gzip, bzip2, xz, lzip, LZ4, Zstandard, LZMA-alone, Unix compress and Brotli streams.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ArchiveDecompressionOptions {
    /// <summary>The stream's compression. Null (the default) detects gzip, bzip2, xz, lzip, LZ4, Zstandard and Unix
    /// compress from their signatures. Brotli and LZMA-alone streams carry no signature and must be named.</summary>
    public ArchiveCompression? Method { get; set; }
    /// <summary>A Zstandard dictionary for frames compressed against shared content. Frames that name a different
    /// dictionary are refused.</summary>
    public ZstandardDictionary? ZstandardDictionary { get; set; }
    /// <summary>Receives the decompressed byte count as output is written.</summary>
    public IProgress<ArchiveProgress>? Progress { get; set; }

    internal const long DefaultMaxWindowBytes = 64L * 1024 * 1024;
    /// <summary>Optional cumulative budget shared with related and nested archive operations.</summary>
    public ArchiveOperationBudget? OperationBudget { get; set; }

    /// <summary>Maximum compressed input bytes. Defaults to 512 MiB.</summary>
    public long MaxInputBytes { get; set; } = 512L * 1024 * 1024;
    /// <summary>Maximum decoded output of the stream. Decoding stops with <see cref="OfficeLimitExceededException"/> as soon as
    /// the output passes it, whatever size the stream declares. Defaults to 1 GiB; set a lower value when the result is held in
    /// memory and the input is not trusted.</summary>
    public long MaxExpandedBytes { get; set; } = 1024L * 1024 * 1024;
    /// <summary>Maximum decompression work for 7z, RAR5, Zstandard, xz, lzip, LZ4 and bzip2. RAR5 charges packed and decoded bytes,
    /// retained history, verification, table setup and filter processing. Zstandard charges each block before decoding it: its input
    /// plus its largest possible output (the block maximum for a compressed block), at least 4 KiB per block. It also
    /// charges at least 4 KiB per skippable frame or its full size when larger, the dictionary copied into every frame that uses one, and the history copied
    /// when it grows or when a long window slides. xz and lzip charge every decoded byte, 68 KiB before each block or
    /// member decoder is created and each reset of the LZMA models. xz also charges 4 KiB per stream, scanned stream padding
    /// and one pass over the decoded bytes for each Delta or branch filter.
    /// ZIP LZMA and LZMA-alone charge packed and decoded work, decoder setup, model initialization and history copying.
    /// LZ4 charges packed bytes, block and frame overhead,
    /// decoded bytes, checksum passes and retained history copies. Brotli charges prefix tables, context maps,
    /// metadata, commands and decoded bytes. Defaults to 2 GiB.</summary>
    public long MaxDecompressionWorkBytes { get; set; } = 2L * 1024 * 1024 * 1024;
    /// <summary>Maximum decoder history or block capacity, checked before any history is
    /// allocated. Defaults to 64 MiB. For Zstandard that covers zstd's default parameters at levels up to 19; levels 20 to
    /// 22 with <c>--ultra</c>, and <c>--long</c> or an explicit <c>windowLog</c>, can declare 128 MiB or more and need a
    /// higher limit. It applies to the window descriptor, to the declared content size of a single-segment frame, which is
    /// that frame's window, and to the content of a supplied dictionary. Each frame starts with a buffer for its dictionary
    /// and two blocks. For xz and lzip it applies to each block's LZMA2 dictionary and each member's LZMA dictionary; the
    /// presets up to <c>xz -9</c> (64 MiB) and <c>lzip -9</c> (32 MiB) fit the default. ZIP LZMA and LZMA-alone
    /// apply a 4 KiB minimum and a 512 MiB managed maximum to the declared dictionary. History grows towards the
    /// window only as output is produced. LZ4 requires an allowance of at least its fixed 64 KiB window.
    /// bzip2 checks the level's declared block capacity of 100,000 to 900,000 bytes.
    /// For BCJ2 inputs, LZMA dictionaries are raised to at least 4 KiB. LZMA and LZMA2 then cap history at the decoded input size.
    /// Brotli checks its RFC 7932 window declaration before allocating history.
    /// Unix compress bounds its dictionary and phrase workspace at eight bytes per code slot.
    /// RAR5 also enforces the reader’s separate dictionary limit. It bounds retained history by the group starter's dictionary
    /// and the unpacked size of the required prefix. Legacy RAR version 29 retains at most 4 MiB of history under this limit.</summary>
    public long MaxWindowBytes { get; set; } = DefaultMaxWindowBytes;

    internal ArchiveLimits Limits() => new(new ArchiveExtractionOptions {
        OperationBudget = OperationBudget, MaxWindowBytes = MaxWindowBytes, MaxInputBytes = MaxInputBytes, MaxEntryBytes = long.MaxValue,
        MaxExpandedBytes = MaxExpandedBytes, MaxDecompressionWorkBytes = MaxDecompressionWorkBytes
    });
}
