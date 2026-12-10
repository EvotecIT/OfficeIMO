using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

/// <summary>Integrity checks an xz stream can declare.</summary>
public enum XzCheck {
    /// <summary>No integrity check.</summary>
    None = 0x00,
    /// <summary>CRC-32 of each block's uncompressed data.</summary>
    Crc32 = 0x01,
    /// <summary>CRC-64 (ECMA-182) of each block's uncompressed data.</summary>
    Crc64 = 0x04,
    /// <summary>SHA-256 of each block's uncompressed data.</summary>
    Sha256 = 0x0A
}

/// <summary>Outcome of decompressing an xz file.</summary>
internal sealed class XzReadResult {
    internal XzReadResult(int streamCount, int blockCount, XzCheck check, long length) {
        StreamCount = streamCount;
        BlockCount = blockCount;
        Check = check;
        Length = length;
    }

    /// <summary>Concatenated xz streams decoded.</summary>
    public int StreamCount { get; }

    /// <summary>Blocks decoded across all streams.</summary>
    public int BlockCount { get; }

    /// <summary>Integrity check declared by the last stream.</summary>
    public XzCheck Check { get; }

    /// <summary>Decompressed bytes written to the destination.</summary>
    public long Length { get; }
}

/// <summary>Outcome of decompressing an lzip file.</summary>
internal sealed class LzipReadResult {
    internal LzipReadResult(int memberCount, long length) {
        MemberCount = memberCount;
        Length = length;
    }

    /// <summary>Members decoded. Concatenated members form one decompressed stream.</summary>
    public int MemberCount { get; }

    /// <summary>Decompressed bytes written to the destination.</summary>
    public long Length { get; }
}

/// <summary>Reads and writes xz files in managed code.</summary>
internal static partial class XzArchive {
    /// <summary>Decompresses every stream from the current position of <paramref name="source"/> into
    /// <paramref name="destination"/>, verifying block checks (CRC-32, CRC-64 or SHA-256), declared sizes, the index and
    /// the stream footer. Blocks can use Delta, x86, ARM and ARM64 filters before LZMA2.</summary>
    /// <remarks>Input is bounded by <see cref="ArchiveDecompressionOptions.MaxInputBytes"/>; output by the smaller of
    /// <see cref="ArchiveDecompressionOptions.MaxEntryBytes"/> and <see cref="ArchiveDecompressionOptions.MaxExpandedBytes"/>, and it is
    /// charged to the operation budget as selected bytes. LZMA2 dictionaries are bounded by
    /// <see cref="ArchiveDecompressionOptions.MaxWindowBytes"/>, and decode work by <see cref="ArchiveDecompressionOptions.MaxDecompressionWorkBytes"/>.
    /// The source stays open. Seekable input is bounded to the bytes present when decoding starts, and on success the
    /// source is left at the end of them. Nonseekable input is snapshotted through its end first, within the input limit.
    /// Output is written as it is decoded, so a failure can leave a partial result in the destination.
    /// <paramref name="destination"/> must be a different stream from <paramref name="source"/>.</remarks>
    /// <exception cref="ArchiveCorruptionException">The input is not xz, is truncated, or fails a check.</exception>
    /// <exception cref="NotSupportedException">The input uses an unsupported filter or check type, or a
    /// block with a dictionary of 2 GiB or more needs more history than one buffer holds.</exception>
    /// <exception cref="OfficeInspectionResourceLimitException">A configured limit is exceeded.</exception>
    public static XzReadResult Decompress(Stream source, Stream destination, ArchiveDecompressionOptions? options = null,
        CancellationToken cancellationToken = default) {
        XzDecodeResult result = CompressedStreams.Run(source, destination, options, cancellationToken, XzDecoder.FormatName, XzDecoder.Decode);
        return new XzReadResult(result.Streams, result.Blocks, result.Check, result.Length);
    }
}

/// <summary>Reads and writes lzip files in managed code.</summary>
internal static class LzipArchive {
    /// <summary>Creates a deterministic lzip writer that emits one member. Dispose it to finish the member and optionally
    /// close the destination.</summary>
    /// <remarks>The level selects the LZMA dictionary, from 64 KiB at <see cref="ArchiveCompressionLevel.Fastest"/> to
    /// 64 MiB at <see cref="ArchiveCompressionLevel.Smallest"/> (8 MiB by default), and the match search, as for
    /// <see cref="XzArchive"/>. The same input and level give the same bytes on every platform and target framework.
    /// The destination can be nonseekable.</remarks>
    public static Stream CreateWriter(Stream destination, ArchiveCompressionLevel level = ArchiveCompressionLevel.Default,
        bool leaveOpen = false) => new LzipWriteStream(destination, leaveOpen, level);

    /// <summary>Compresses the source from its current position through EOF as one deterministic lzip member.
    /// Both streams stay open. Cancellation or an I/O failure can leave incomplete output.</summary>
    public static void Compress(Stream source, Stream destination, ArchiveCompressionLevel level = ArchiveCompressionLevel.Default,
        CancellationToken cancellationToken = default) {
        CompressedInput.CheckStreams(source, destination);
        cancellationToken.ThrowIfCancellationRequested();
        using var writer = new LzipWriteStream(destination, leaveOpen: true, level, cancellationToken);
        try {
            var buffer = new byte[81920];
            int count;
            while ((count = source.Read(buffer, 0, buffer.Length)) > 0) {
                cancellationToken.ThrowIfCancellationRequested();
                writer.Write(buffer, 0, count);
            }
            writer.Finish();
        } catch {
            writer.Abort();
            throw;
        }
    }

    /// <summary>Decompresses every member from the current position of <paramref name="source"/> into
    /// <paramref name="destination"/>, verifying each member's CRC-32, data size and member size. Data after the last
    /// member is rejected.</summary>
    /// <remarks>Limits apply as for <see cref="XzArchive.Decompress"/>; member dictionaries are bounded by
    /// <see cref="ArchiveDecompressionOptions.MaxWindowBytes"/>.</remarks>
    /// <exception cref="ArchiveCorruptionException">The input is not lzip, is truncated, or fails a check.</exception>
    /// <exception cref="OfficeInspectionResourceLimitException">A configured limit is exceeded.</exception>
    public static LzipReadResult Decompress(Stream source, Stream destination, ArchiveDecompressionOptions? options = null,
        CancellationToken cancellationToken = default) {
        (int members, long length) = CompressedStreams.Run(source, destination, options, cancellationToken, LzipDecoder.FormatName, LzipDecoder.Decode);
        return new LzipReadResult(members, length);
    }
}

internal static class CompressedStreams {
    internal static T Run<T>(Stream source, Stream destination, ArchiveDecompressionOptions? options, CancellationToken cancellationToken,
        string formatName, Func<Stream, Stream, CompressedStreamSettings, T> decode) {
        CompressedInput.CheckStreams(source, destination);
        ArchiveDecompressionOptions effective = options ?? new ArchiveDecompressionOptions();
        long maxWindow = CompressedInput.MaxWindow(effective);
        // A call that is already cancelled admits nothing, so it leaves a shared operation budget untouched.
        cancellationToken.ThrowIfCancellationRequested();
        var limits = effective.Limits();
        using CompressedInput input = CompressedInput.Open(source, limits, formatName, cancellationToken);
        bool entryLimit = limits.Entry <= limits.Expanded;
        var settings = new CompressedStreamSettings(
            entryLimit ? limits.Entry : limits.Expanded,
            entryLimit ? nameof(ArchiveDecompressionOptions.MaxEntryBytes) : nameof(ArchiveDecompressionOptions.MaxExpandedBytes),
            maxWindow,
            new ArchiveBlockBudget(limits),
            bytes => limits.Operation.Select(bytes),
            cancellationToken);
        T result = decode(input.Stream, destination, settings);
        input.Complete();
        return result;
    }
}
