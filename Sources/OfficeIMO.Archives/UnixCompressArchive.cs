using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

/// <summary>Managed decompression of a single Unix compress (.Z) stream.</summary>
internal static class UnixCompressArchive {
    /// <summary>Decodes a .Z stream and returns its decoded byte count. Both streams remain open.
    /// Use archive inspection or extraction to stage output before publication.</summary>
    /// <param name="source">The readable stream positioned at the Unix compress header.</param>
    /// <param name="destination">The stream that receives decoded bytes.</param>
    /// <param name="options">Optional input, decoder workspace, work and output limits.</param>
    /// <param name="cancellationToken">A token that cancels decompression.</param>
    /// <returns>The number of decoded bytes.</returns>
    public static long Decompress(Stream source, Stream destination, ArchiveDecompressionOptions? options = null,
        CancellationToken cancellationToken = default) =>
        CompressedStreams.Run(source, destination, options, cancellationToken, UnixCompressDecoder.FormatName, UnixCompressDecoder.Decode);
}
