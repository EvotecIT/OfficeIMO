using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

/// <summary>Outcome of decompressing an LZ4 frame stream.</summary>
internal sealed class Lz4ReadResult {
    internal Lz4ReadResult(long frames, long skippableFrames, long length, bool checksummed) {
        FrameCount = frames;
        SkippableFrameCount = skippableFrames;
        Length = length;
        Checksummed = checksummed;
    }

    /// <summary>Number of LZ4 data frames decoded.</summary>
    public long FrameCount { get; }
    /// <summary>Number of skippable frames consumed without interpreting their data.</summary>
    public long SkippableFrameCount { get; }
    /// <summary>Decompressed bytes written to the destination.</summary>
    public long Length { get; }
    internal bool Checksummed { get; }
}

/// <summary>Reads and writes LZ4 frame streams in managed code.</summary>
internal static partial class Lz4Archive {
    /// <summary>Decompresses concatenated LZ4 frames, including independent and linked blocks, into the destination.
    /// Optional block and content checksums and declared content sizes are verified.</summary>
    /// <remarks>Uses the input, output, history, and work limits in <see cref="ArchiveDecompressionOptions"/>. Both streams
    /// stay open. Input starts at the source's current position and uses a bounded snapshot if nonseekable.
    /// A failure can leave partial output. Use archive extraction or inspection for verified publication.</remarks>
    /// <exception cref="ArchiveCorruptionException">The input is not a complete valid LZ4 stream.</exception>
    /// <exception cref="NotSupportedException">The frame declares a preset dictionary or unsupported version.</exception>
    /// <exception cref="OfficeInspectionResourceLimitException">A configured limit is exceeded.</exception>
    public static Lz4ReadResult Decompress(Stream source, Stream destination, ArchiveDecompressionOptions? options = null,
        CancellationToken cancellationToken = default) =>
        CompressedStreams.Run(source, destination, options, cancellationToken, Lz4FrameDecoder.FormatName, Lz4FrameDecoder.Decode);
}
