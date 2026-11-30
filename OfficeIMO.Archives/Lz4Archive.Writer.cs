using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

public static partial class Lz4Archive {
    /// <summary>Returns a stream that writes one deterministic LZ4 frame with independent 64 KiB blocks and
    /// block and content checksums. Dispose the writer to finish the frame.</summary>
    /// <remarks>Intermediate flushes flush the destination while keeping a partial block buffered.</remarks>
    public static Stream CreateWriter(Stream destination, bool leaveOpen = false) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        return new Lz4FrameWriteStream(destination, leaveOpen);
    }

    /// <summary>Compresses the source from its current position through EOF as one deterministic LZ4 frame.
    /// Both streams stay open. Cancellation or I/O failure can leave an incomplete frame in the destination.</summary>
    public static void Compress(Stream source, Stream destination, CancellationToken cancellationToken = default) {
        CompressedInput.CheckStreams(source, destination);
        cancellationToken.ThrowIfCancellationRequested();
        using var writer = new Lz4FrameWriteStream(destination, leaveOpen: true, cancellationToken);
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
