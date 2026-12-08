using OfficeIMO.Archives.Compression;
using OfficeIMO.Compression;

namespace OfficeIMO.Archives;

/// <summary>Reads and writes single Brotli (RFC 7932) streams in managed code.</summary>
public static class BrotliArchive {
    private const string FormatName = "Brotli";

    /// <summary>Creates a deterministic Brotli writer. Dispose it to finish the stream.</summary>
    /// <remarks>Intermediate flushes flush the destination and retain a partial meta-block.</remarks>
    public static Stream CreateWriter(Stream destination, bool leaveOpen = false) =>
        CreateWriter(destination, ArchiveCompressionLevel.Default, leaveOpen);

    /// <summary>Creates a Brotli writer using the selected compression effort and window.</summary>
    public static Stream CreateWriter(Stream destination, ArchiveCompressionLevel level, bool leaveOpen) =>
        new ManagedBrotliWriteStream(destination, Level(level), leaveOpen);

    /// <summary>Compresses the source from its current position through EOF. Both streams remain open.</summary>
    public static void Compress(Stream source, Stream destination, CancellationToken cancellationToken = default) =>
        Compress(source, destination, ArchiveCompressionLevel.Default, cancellationToken);

    /// <summary>Compresses the source through EOF at the selected level and leaves both streams open.</summary>
    /// <remarks>Cancellation or an I/O failure can leave an incomplete stream in the destination.</remarks>
    public static void Compress(Stream source, Stream destination, ArchiveCompressionLevel level, CancellationToken cancellationToken) {
        CompressedInput.CheckStreams(source, destination);
        cancellationToken.ThrowIfCancellationRequested();
        using var writer = new ManagedBrotliWriteStream(destination, Level(level), leaveOpen: true, cancellationToken);
        try {
            var buffer = new byte[65536];
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = source.Read(buffer, 0, buffer.Length);
                if (read == 0) break;
                writer.Write(buffer, 0, read);
            }
            cancellationToken.ThrowIfCancellationRequested();
        } catch {
            writer.Abort();
            throw;
        }
    }

    /// <summary>Decodes a complete RFC 7932 stream, returning the number of decoded bytes. Both streams remain open.</summary>
    /// <remarks>Input begins at the source's current position. Seekable input is bounded to its initial length.
    /// Nonseekable input is captured under the input limit before decoding. The destination can contain partial output
    /// on failure. Brotli framing has no checksum. Padding and exact EOF are checked.</remarks>
    /// <exception cref="ArchiveCorruptionException">The input is malformed, truncated or followed by trailing data.</exception>
    /// <exception cref="OfficeInspectionResourceLimitException">A configured resource limit is exceeded.</exception>
    /// <exception cref="NotSupportedException">The input uses large-window Brotli, outside RFC 7932.</exception>
    public static long Decompress(Stream source, Stream destination, ArchiveReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        CompressedInput.CheckStreams(source, destination);
        cancellationToken.ThrowIfCancellationRequested();
        ArchiveLimits limits = (options ?? new ArchiveReadOptions()).Limits();
        using CompressedInput input = CompressedInput.Open(source, limits, FormatName, cancellationToken);
        bool entryLimit = limits.Entry <= limits.Expanded;
        long length = Decode(input.Stream, destination, entryLimit ? limits.Entry : limits.Expanded,
            entryLimit ? nameof(ArchiveReadOptions.MaxEntryBytes) : nameof(ArchiveReadOptions.MaxExpandedBytes),
            limits, new ArchiveBlockBudget(limits), select: true, cancellationToken);
        input.Complete();
        return length;
    }

    internal static long Decode(Stream source, Stream destination, long maximumOutput, string outputLimit,
        ArchiveLimits limits, ArchiveBlockBudget budget, bool select, CancellationToken token) {
        long metadata = 0;
        using var decoder = new ManagedBrotliReadStream(source, maximumOutput, limits.Window, leaveOpen: true,
            chargeWork: work => budget.Charge(0, work),
            chargeMetadata: size => ArchiveLimits.Add(ref metadata, size, limits.Metadata, nameof(ArchiveInspectionOptions.MaxMetadataBytes)),
            chargeOutput: bytes => budget.Charge(bytes, bytes),
            cancellationToken: token);
        var buffer = new byte[65536];
        try {
            int read;
            while ((read = decoder.Read(buffer, 0, buffer.Length)) != 0) {
                if (select) limits.Operation.Select(read);
                destination.Write(buffer, 0, read);
            }
        } catch (ManagedBrotliFormatException error) {
            throw new ArchiveCorruptionException(FormatName, error.Offset, error.Expected, error);
        } catch (OfficeInspectionResourceLimitException error) when (error.Owner == FormatName) {
            throw ArchiveLimits.Exceeded(error.LimitName == ManagedBrotliReadStream.OutputLimitName ? outputLimit : nameof(ArchiveReadOptions.MaxWindowBytes), error.Maximum);
        }
        token.ThrowIfCancellationRequested();
        return budget.Expanded;
    }

    private static ManagedBrotliLevel Level(ArchiveCompressionLevel level) => level switch {
        ArchiveCompressionLevel.Default => ManagedBrotliLevel.Default,
        ArchiveCompressionLevel.Fastest => ManagedBrotliLevel.Fastest,
        ArchiveCompressionLevel.Fast => ManagedBrotliLevel.Fast,
        ArchiveCompressionLevel.Best => ManagedBrotliLevel.Best,
        ArchiveCompressionLevel.Smallest => ManagedBrotliLevel.Smallest,
        _ => throw new ArgumentOutOfRangeException(nameof(level))
    };
}
