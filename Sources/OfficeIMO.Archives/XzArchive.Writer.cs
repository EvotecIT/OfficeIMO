using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

internal static partial class XzArchive {
    /// <summary>Creates a deterministic xz stream writer. Dispose it to finish the stream and optionally close the destination.</summary>
    /// <remarks>The default level declares an 8 MiB dictionary. Use Fastest for a reader limited to 64 KiB.
    /// Nonempty input uses one CRC-32 checked LZMA2 block. Intermediate flushes flush the destination
    /// while retaining a partial chunk. The destination can be nonseekable.</remarks>
    public static Stream CreateWriter(Stream destination, bool leaveOpen = false) =>
        CreateWriter(destination, ArchiveCompressionLevel.Default, leaveOpen);

    /// <summary>Creates an xz stream writer using the selected LZMA2 dictionary and compression effort.</summary>
    public static Stream CreateWriter(Stream destination, ArchiveCompressionLevel level, bool leaveOpen,
        ArchivePartEncoding parts = default) =>
        new XzWriteStream(destination, leaveOpen, level, parts: parts);

    /// <summary>Compresses the source from its current position through EOF as one deterministic xz stream.
    /// Both streams stay open. Cancellation or an I/O failure can leave incomplete output.</summary>
    public static void Compress(Stream source, Stream destination, CancellationToken cancellationToken = default) =>
        Compress(source, destination, ArchiveCompressionLevel.Default, cancellationToken);

    /// <summary>Compresses the source through EOF at the selected level and leaves both streams open.</summary>
    public static void Compress(Stream source, Stream destination, ArchiveCompressionLevel level, CancellationToken cancellationToken,
        ArchivePartEncoding parts = default) {
        CompressedInput.CheckStreams(source, destination);
        cancellationToken.ThrowIfCancellationRequested();
        using var writer = new XzWriteStream(destination, leaveOpen: true, level, cancellationToken, parts);
        try {
            var buffer = new byte[81920];
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                int count = source.Read(buffer, 0, buffer.Length);
                cancellationToken.ThrowIfCancellationRequested();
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
