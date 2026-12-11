using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

/// <summary>Outcome of decompressing a Zstandard stream.</summary>
internal sealed class ZstandardReadResult {
    internal ZstandardReadResult(long frameCount, long skippableFrameCount, long length) {
        FrameCount = frameCount;
        SkippableFrameCount = skippableFrameCount;
        Length = length;
    }

    /// <summary>Zstandard frames decoded. Concatenated frames form one decompressed stream.</summary>
    public long FrameCount { get; }

    /// <summary>Skippable frames passed over without interpretation.</summary>
    public long SkippableFrameCount { get; }

    /// <summary>Decompressed bytes written to the destination.</summary>
    public long Length { get; }
}

/// <summary>A Zstandard dictionary for frames compressed against shared content (RFC 8878, section 5).</summary>
public sealed class ZstandardDictionary {
    private ZstandardDictionary(ZstandardDictionaryData data) => Data = data;

    internal ZstandardDictionaryData Data { get; }

    /// <summary>Dictionary ID from the dictionary header, or zero for a raw-content dictionary.</summary>
    public uint Id => Data.Id;

    /// <summary>True when the dictionary carries its own entropy tables and repeat offsets.</summary>
    public bool HasEntropyTables => Data.HasEntropyTables;

    /// <summary>Length of the dictionary content that frames may reference.</summary>
    public int ContentLength => Data.Content.Length;

    /// <summary>Parses a dictionary, such as one written by <c>zstd --train</c>. Bytes without the dictionary magic
    /// number are used as raw content, which must be at least 8 bytes. The content is held to
    /// <see cref="ArchiveDecompressionOptions.MaxWindowBytes"/> of <paramref name="options"/> before it is copied.</summary>
    /// <exception cref="ArchiveCorruptionException">The dictionary header or tables are malformed.</exception>
    /// <exception cref="OfficeInspectionResourceLimitException">The content is larger than the window limit.</exception>
    public static ZstandardDictionary Load(byte[] dictionary, ArchiveDecompressionOptions? options = null) {
        ArgumentNullException.ThrowIfNull(dictionary);
        return new ZstandardDictionary(ZstandardDictionaryData.Parse(dictionary, MaxContent(options)));
    }

    /// <summary>Uses <paramref name="content"/> as a raw-content dictionary, even when it starts with the dictionary magic
    /// number, as <c>zstd</c>'s raw dictionary mode does. Raw content must be at least 8 bytes and has dictionary ID zero.
    /// It is held to <see cref="ArchiveDecompressionOptions.MaxWindowBytes"/> of <paramref name="options"/> before it is copied.</summary>
    /// <exception cref="ArchiveCorruptionException"><paramref name="content"/> is shorter than 8 bytes.</exception>
    /// <exception cref="OfficeInspectionResourceLimitException">The content is larger than the window limit.</exception>
    public static ZstandardDictionary LoadRaw(byte[] content, ArchiveDecompressionOptions? options = null) {
        ArgumentNullException.ThrowIfNull(content);
        return new ZstandardDictionary(ZstandardDictionaryData.Raw(content, MaxContent(options)));
    }

    private static long MaxContent(ArchiveDecompressionOptions? options) {
        long maximum = options?.MaxWindowBytes ?? ArchiveDecompressionOptions.DefaultMaxWindowBytes;
        if (maximum <= 0) throw new ArgumentOutOfRangeException(nameof(options), "MaxWindowBytes must be positive.");
        return maximum;
    }
}

/// <summary>Reads and writes Zstandard (RFC 8878) streams in managed code.</summary>
internal static class ZstandardArchive {
    /// <summary>Creates a stream that writes one checksummed Zstandard frame. Disposing it finishes the frame.</summary>
    /// <remarks>The default level declares a 2 MiB window. Use Fastest for a reader limited to 64 KiB.
    /// Blocks do not depend on the caller's write sizes. Flush forwards completed blocks to the destination.</remarks>
    public static Stream CreateWriter(Stream destination, bool leaveOpen = false) =>
        CreateWriter(destination, ArchiveCompressionLevel.Default, leaveOpen);

    /// <summary>Creates a checksummed Zstandard writer using the selected compression effort and window.</summary>
    public static Stream CreateWriter(Stream destination, ArchiveCompressionLevel level, bool leaveOpen,
        ArchivePartEncoding parts = default) =>
        new ZstandardWriteStream(destination, leaveOpen, level, parts);

    /// <summary>Compresses the source from its current position through EOF as one checksummed Zstandard frame.</summary>
    /// <remarks>Both streams remain open. A failure can leave an incomplete frame in the destination.</remarks>
    public static void Compress(Stream source, Stream destination, CancellationToken cancellationToken = default) =>
        Compress(source, destination, ArchiveCompressionLevel.Default, cancellationToken);

    /// <summary>Compresses the source through EOF at the selected level and leaves both streams open.</summary>
    public static void Compress(Stream source, Stream destination, ArchiveCompressionLevel level, CancellationToken cancellationToken,
        ArchivePartEncoding parts = default) {
        CompressedInput.CheckStreams(source, destination);
        cancellationToken.ThrowIfCancellationRequested();
        using var writer = new ZstandardWriteStream(destination, leaveOpen: true, level, parts, cancellationToken);
        try {
            writer.WriteFrom(source, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
        } catch {
            writer.Abort();
            throw;
        }
    }

    /// <summary>Decompresses every frame from the current position of <paramref name="source"/> into
    /// <paramref name="destination"/>, passing over skippable frames and verifying content sizes and checksums.</summary>
    /// <remarks>Input is bounded by <see cref="ArchiveDecompressionOptions.MaxInputBytes"/>; output by the smaller of
    /// <see cref="ArchiveDecompressionOptions.MaxEntryBytes"/> and <see cref="ArchiveDecompressionOptions.MaxExpandedBytes"/>, and it is
    /// charged to the operation budget as selected bytes, and decode work by
    /// <see cref="ArchiveDecompressionOptions.MaxDecompressionWorkBytes"/>. Windows, including the declared content
    /// size of a single-segment frame, and dictionary content are bounded by <see cref="ArchiveDecompressionOptions.MaxWindowBytes"/>.
    /// The source stays open. Seekable input is bounded to the bytes
    /// present when decoding starts, and on success the source is left at the end of them. Nonseekable input is snapshotted
    /// through its end first, within the input limit. Output is written block by block, so a failure can leave a
    /// partial result in the destination. <paramref name="destination"/> must be a different stream from
    /// <paramref name="source"/> and must not write over the data being read.</remarks>
    /// <exception cref="ArchiveCorruptionException">The input is not Zstandard, is truncated, or fails a checksum.</exception>
    /// <exception cref="OfficeInspectionResourceLimitException">A configured limit is exceeded.</exception>
    public static ZstandardReadResult Decompress(Stream source, Stream destination, ArchiveDecompressionOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Decode(source, destination, null, options, cancellationToken);

    /// <summary>Decompresses frames that were compressed against <paramref name="dictionary"/>. A frame that names a
    /// different dictionary ID is rejected, and so is a frame that names any dictionary when
    /// <paramref name="dictionary"/> is raw content, which has no ID.</summary>
    /// <inheritdoc cref="Decompress(Stream, Stream, ArchiveDecompressionOptions?, CancellationToken)"/>
    public static ZstandardReadResult DecompressWithDictionary(Stream source, Stream destination, ZstandardDictionary dictionary,
        ArchiveDecompressionOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(dictionary);
        return Decode(source, destination, dictionary, options, cancellationToken);
    }

    private static ZstandardReadResult Decode(Stream source, Stream destination, ZstandardDictionary? dictionary,
        ArchiveDecompressionOptions? options, CancellationToken cancellationToken) {
        CompressedInput.CheckStreams(source, destination);
        ArchiveDecompressionOptions effective = options ?? new ArchiveDecompressionOptions();
        long maxWindow = CompressedInput.MaxWindow(effective);
        // A call that is already cancelled admits nothing, so it leaves a shared operation budget untouched.
        cancellationToken.ThrowIfCancellationRequested();
        // Dictionary content becomes history in every frame, so it is admitted against the window limit up front.
        if (dictionary != null && dictionary.ContentLength > maxWindow)
            throw ArchiveLimits.Exceeded(nameof(ArchiveDecompressionOptions.MaxWindowBytes), maxWindow);
        var limits = effective.Limits();
        using CompressedInput input = CompressedInput.Open(source, limits, ZstandardDecoder.FormatName, cancellationToken);
        bool entryLimit = limits.Entry <= limits.Expanded;
        var settings = new ZstandardDecoderSettings(
            entryLimit ? limits.Entry : limits.Expanded,
            entryLimit ? nameof(ArchiveDecompressionOptions.MaxEntryBytes) : nameof(ArchiveDecompressionOptions.MaxExpandedBytes),
            maxWindow,
            new ArchiveBlockBudget(limits),
            bytes => limits.Operation.Select(bytes),
            dictionary?.Data,
            cancellationToken);
        ZstandardDecodeResult result = ZstandardDecoder.Decode(input.Stream, destination, settings);
        // The decoder skips over skippable frames by seeking the view, so leave the caller after everything it consumed.
        input.Complete();
        return new ZstandardReadResult(result.Frames, result.SkippableFrames, result.Length);
    }
}
