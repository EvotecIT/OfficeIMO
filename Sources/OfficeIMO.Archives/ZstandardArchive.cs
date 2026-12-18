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
    private readonly byte[] _bytes;

    private ZstandardDictionary(ZstandardDictionaryData data, byte[] bytes) {
        Data = data;
        _bytes = bytes;
    }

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
    /// <exception cref="OfficeInvalidFileException">The dictionary header or tables are malformed.</exception>
    /// <exception cref="OfficeLimitExceededException">The content is larger than the window limit.</exception>
    /// <param name="bytes">The dictionary. A byte array converts implicitly.</param>
    /// <param name="options">Holds <see cref="ArchiveDecompressionOptions.MaxWindowBytes"/>, or null for the default.</param>
    /// <param name="cancellationToken">Cancels before the dictionary is parsed.</param>
    public static ZstandardDictionary Load(ReadOnlyMemory<byte> bytes, ArchiveDecompressionOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] source = WholeArray(bytes);
        return new ZstandardDictionary(ZstandardDictionaryData.Parse(source, MaxContent(options)), bytes.ToArray());
    }

    /// <summary>Uses <paramref name="bytes"/> as a raw-content dictionary, even when it starts with the dictionary magic
    /// number, as <c>zstd</c>'s raw dictionary mode does. Raw content must be at least 8 bytes and has dictionary ID zero.
    /// It is held to <see cref="ArchiveDecompressionOptions.MaxWindowBytes"/> of <paramref name="options"/> before it is copied.</summary>
    /// <exception cref="OfficeInvalidFileException"><paramref name="bytes"/> is shorter than 8 bytes.</exception>
    /// <exception cref="OfficeLimitExceededException">The content is larger than the window limit.</exception>
    /// <param name="bytes">The raw content. A byte array converts implicitly.</param>
    /// <param name="options">Holds <see cref="ArchiveDecompressionOptions.MaxWindowBytes"/>, or null for the default.</param>
    /// <param name="cancellationToken">Cancels before the content is copied.</param>
    public static ZstandardDictionary LoadRaw(ReadOnlyMemory<byte> bytes, ArchiveDecompressionOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] source = WholeArray(bytes);
        return new ZstandardDictionary(ZstandardDictionaryData.Raw(source, MaxContent(options)), bytes.ToArray());
    }

    // Parsing checks the content against the window limit before copying it, so an array the caller passed is read in place.
    private static byte[] WholeArray(ReadOnlyMemory<byte> bytes) =>
        System.Runtime.InteropServices.MemoryMarshal.TryGetArray(bytes, out ArraySegment<byte> segment)
            && segment.Offset == 0 && segment.Count == segment.Array!.Length ? segment.Array : bytes.ToArray();

    /// <summary>Trains a dictionary from samples of the data it will compress, such as individual records, messages or
    /// small files, for <see cref="ArchiveCompressionOptions.ZstandardDictionary"/>. The result has entropy tables and an ID,
    /// and <c>zstd -D</c> reads it like one from <c>zstd --train</c>.</summary>
    /// <param name="samples">The samples, each a whole input as it will be compressed. Content shared by at least two
    /// samples is what the dictionary keeps, so many small samples train better than a few large ones.</param>
    /// <param name="maxSize">The largest dictionary to write, from 1 KiB to 4 MiB. Defaults to 110 KiB. The dictionary
    /// is smaller when the samples share less, or hold less in total.</param>
    /// <param name="id">The dictionary ID, which frames record so readers can tell dictionaries apart. Null, the default,
    /// derives one from the content in the range RFC 8878 leaves for private use, 32,768 and up.</param>
    /// <param name="cancellationToken">Cancels training.</param>
    /// <remarks>The result depends only on the samples, their order and the arguments. Training keeps the samples in memory
    /// with an index of their 8-byte strings: up to about 16 bytes per sample byte while it chooses the content, and more
    /// while the index is built when most strings are distinct. It compresses the samples a few times to choose the content.</remarks>
    /// <exception cref="ArgumentException">The samples hold fewer than 8 bytes, or more than 2 GiB together.</exception>
    /// <exception cref="ArgumentOutOfRangeException"><paramref name="maxSize"/> is out of range or <paramref name="id"/> is zero.</exception>
    public static ZstandardDictionary Train(IEnumerable<byte[]> samples, int maxSize = 110 * 1024, uint? id = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(samples);
        if (maxSize < 1024 || maxSize > 4 * 1024 * 1024)
            throw new ArgumentOutOfRangeException(nameof(maxSize), "The dictionary size must be from 1 KiB to 4 MiB.");
        if (id == 0) throw new ArgumentOutOfRangeException(nameof(id), "A trained dictionary needs a non-zero ID.");
        // The samples may be read as they are enumerated, so a cancelled call reads no more of them.
        var list = new List<byte[]>();
        cancellationToken.ThrowIfCancellationRequested();
        foreach (byte[] sample in samples) {
            cancellationToken.ThrowIfCancellationRequested();
            if (sample == null) throw new ArgumentException("A sample is null.", nameof(samples));
            // An empty sample has nothing to learn from.
            if (sample.Length > 0) list.Add(sample);
        }
        byte[] bytes = ZstandardDictionaryTrainer.Train(list, maxSize, id, ArchiveCompressionLevel.Default, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return new ZstandardDictionary(ZstandardDictionaryData.Parse(bytes, long.MaxValue), bytes);
    }

    /// <summary>The dictionary as bytes: what <see cref="Load"/> or <see cref="LoadRaw"/> was given, or the trained
    /// dictionary in the RFC 8878 format, to save for readers and for <c>zstd -D</c>.</summary>
    public byte[] ToBytes() => (byte[])_bytes.Clone();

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
        ArchivePartEncoding parts = default, ZstandardDictionaryData? dictionary = null) =>
        new ZstandardWriteStream(destination, leaveOpen, level, parts, dictionary: dictionary);

    /// <summary>Compresses the source from its current position through EOF as one checksummed Zstandard frame.</summary>
    /// <remarks>Both streams remain open. A failure can leave an incomplete frame in the destination.</remarks>
    public static void Compress(Stream source, Stream destination, CancellationToken cancellationToken = default) =>
        Compress(source, destination, ArchiveCompressionLevel.Default, cancellationToken);

    /// <summary>Compresses the source through EOF at the selected level and leaves both streams open.</summary>
    public static void Compress(Stream source, Stream destination, ArchiveCompressionLevel level, CancellationToken cancellationToken,
        ArchivePartEncoding parts = default, ZstandardDictionaryData? dictionary = null) {
        CompressedInput.CheckStreams(source, destination);
        cancellationToken.ThrowIfCancellationRequested();
        using var writer = new ZstandardWriteStream(destination, leaveOpen: true, level, parts, cancellationToken, dictionary);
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
    /// <exception cref="OfficeInvalidFileException">The input is not Zstandard, is truncated, or fails a checksum.</exception>
    /// <exception cref="OfficeLimitExceededException">A configured limit is exceeded.</exception>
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
