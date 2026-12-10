using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

/// <summary>Reads and writes bzip2 streams in managed code.</summary>
internal static class BZip2Archive {
    /// <summary>Decompresses complete concatenated bzip2 members and checks their block and stream checksums.
    /// Returns the number of decoded bytes. Both streams remain open.</summary>
    /// <remarks>Input starts at the source's current position. Uses the input, output and work limits in
    /// <see cref="ArchiveDecompressionOptions"/>. A failure can leave partial output. Use archive extraction or
    /// inspection for verified publication. Legacy randomized blocks are unsupported.</remarks>
    public static long Decompress(Stream source, Stream destination, ArchiveDecompressionOptions? options = null,
        CancellationToken cancellationToken = default) =>
        CompressedStreams.Run(source, destination, options, cancellationToken, "bzip2",
            static (input, output, settings) => BZip2Decoder.Decode(input, (buffer, offset, count) => {
                settings.Select?.Invoke(count);
                output.Write(buffer, offset, count);
            }, settings.MaximumOutput, settings.OutputLimitName, settings.Budget, settings.CancellationToken, allowConcatenated: true));

    /// <summary>Creates a deterministic bzip2 stream writer. Dispose it to finish the member.</summary>
    /// <remarks>The default level declares a 900,000-byte block capacity. Use Fastest for a reader limited to 100,000
    /// bytes. Intermediate flushes retain a partial block so output is independent of write boundaries.</remarks>
    public static Stream CreateWriter(Stream destination, bool leaveOpen = false) =>
        CreateWriter(destination, ArchiveCompressionLevel.Default, leaveOpen);

    /// <summary>Creates a bzip2 writer with the selected block size and Huffman search effort.</summary>
    public static Stream CreateWriter(Stream destination, ArchiveCompressionLevel level, bool leaveOpen) =>
        new BZip2WriteStream(destination, leaveOpen, level);

    /// <summary>Compresses the source from its current position through EOF as one deterministic bzip2 member.
    /// Both streams remain open. Cancellation or an I/O failure can leave incomplete output.</summary>
    public static void Compress(Stream source, Stream destination, CancellationToken cancellationToken = default) =>
        Compress(source, destination, ArchiveCompressionLevel.Default, cancellationToken);

    /// <summary>Compresses the source through EOF at the selected level and leaves both streams open.</summary>
    public static void Compress(Stream source, Stream destination, ArchiveCompressionLevel level, CancellationToken cancellationToken) {
        CompressedInput.CheckStreams(source, destination);
        cancellationToken.ThrowIfCancellationRequested();
        using var writer = new BZip2WriteStream(destination, leaveOpen: true, level, cancellationToken);
        try {
            var buffer = new byte[65536];
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                int count = source.Read(buffer, 0, buffer.Length);
                if (count == 0) break;
                writer.Write(buffer, 0, count);
            }
            writer.Finish();
        } catch {
            writer.Abort();
            throw;
        }
    }
}
