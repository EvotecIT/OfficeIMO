using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

public static partial class XzArchive {
    /// <summary>Creates a deterministic xz stream writer. Dispose it to finish the stream and optionally close the destination.</summary>
    /// <remarks>Nonempty input uses one CRC-32 checked LZMA2 block and a 64 KiB dictionary. Intermediate flushes flush
    /// the destination while retaining a partial chunk. The destination can be nonseekable.</remarks>
    public static Stream CreateWriter(Stream destination, bool leaveOpen = false) =>
        new XzWriteStream(destination, leaveOpen);

    /// <summary>Compresses the source from its current position through EOF as one deterministic xz stream.
    /// Both streams stay open. Cancellation or an I/O failure can leave incomplete output.</summary>
    public static void Compress(Stream source, Stream destination, CancellationToken cancellationToken = default) {
        CompressedInput.CheckStreams(source, destination);
        cancellationToken.ThrowIfCancellationRequested();
        using var writer = new XzWriteStream(destination, leaveOpen: true, cancellationToken);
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
