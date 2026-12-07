using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

public static partial class Lz4Archive {
    /// <summary>Returns a stream that writes one deterministic LZ4 frame with
    /// block and content checksums. Dispose the writer to finish the frame.</summary>
    /// <remarks>The default level uses linked 256 KiB blocks. Fastest uses independent 64 KiB blocks.
    /// Intermediate flushes flush the destination while keeping a partial block buffered.</remarks>
    public static Stream CreateWriter(Stream destination, bool leaveOpen = false) =>
        CreateWriter(destination, ArchiveCompressionLevel.Default, leaveOpen);

    /// <summary>Creates an LZ4 frame writer using the selected block layout and matching effort.</summary>
    public static Stream CreateWriter(Stream destination, ArchiveCompressionLevel level, bool leaveOpen) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        return new Lz4FrameWriteStream(destination, leaveOpen, level);
    }

    /// <summary>Compresses the source from its current position through EOF as one deterministic LZ4 frame.
    /// Both streams stay open. Cancellation or I/O failure can leave an incomplete frame in the destination.</summary>
    public static void Compress(Stream source, Stream destination, CancellationToken cancellationToken = default) =>
        Compress(source, destination, ArchiveCompressionLevel.Default, cancellationToken);

    /// <summary>Compresses the source through EOF at the selected level and leaves both streams open.</summary>
    public static void Compress(Stream source, Stream destination, ArchiveCompressionLevel level, CancellationToken cancellationToken) {
        CompressedInput.CheckStreams(source, destination);
        cancellationToken.ThrowIfCancellationRequested();
        using var writer = new Lz4FrameWriteStream(destination, leaveOpen: true, level, cancellationToken);
        try {
            var buffer = new byte[Lz4BlockEncoder.BlockSize];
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
