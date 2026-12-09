using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

/// <summary>Reads single LZMA-alone (.lzma) members in managed code.</summary>
internal static class LzmaAloneArchive {
    /// <summary>Decompresses one complete LZMA-alone member from the source's current position through EOF.
    /// Validates framing before writing to the destination and returns the decoded byte count. Both streams remain open.</summary>
    /// <remarks>LZMA-alone carries no checksum. A destination I/O failure or cancellation during the final copy can leave partial output.</remarks>
    public static long Decompress(Stream source, Stream destination, ArchiveDecompressionOptions? options = null,
        CancellationToken cancellationToken = default) {
        CompressedInput.CheckStreams(source, destination);
        var limits = (options ?? new ArchiveDecompressionOptions()).Limits();
        using Stream input = ArchiveFormatReader.Snapshot(source, limits, cancellationToken);
        using var decoded = new ArchiveSpillStream();
        long length = LzmaMemberDecoder.DecodeAlone(input, decoded, limits, new ArchiveBlockBudget(limits), cancellationToken);
        limits.Operation.Select(length);
        cancellationToken.ThrowIfCancellationRequested();
        decoded.CopyTo(destination, cancellationToken);
        return length;
    }
}
