namespace OfficeIMO.Drawing;

internal static partial class OfficeRasterImageDecoder {
    /// <summary>Reads owned encoded bytes within the shared raster size and working-memory limits.</summary>
    /// <remarks>
    /// Reads from the current position, leaves the stream open, and restores a seekable stream's
    /// original position on success or failure. A nonseekable stream is consumed and may advance
    /// one byte beyond the size limit to detect excess input. Returned bytes never borrow a
    /// caller-owned memory buffer. This operation bounds input; it does not validate an image format.
    /// </remarks>
    /// <exception cref="InvalidDataException">The input is empty or incomplete.</exception>
    /// <exception cref="OfficeIMO.OfficeLimitExceededException">The input exceeds the configured limits.</exception>
    internal static byte[] ReadEncodedBytes(Stream stream, OfficeRasterDecodeOptions? options = null) {
        return ReadEncodedBytes(stream, out _, options);
    }

    // Carries known caller-owned backing storage into parsers using the owned result.
    internal static byte[] ReadEncodedBytes(Stream stream, out long additionallyRetainedBytes, OfficeRasterDecodeOptions? options = null) {
        ArgumentNullException.ThrowIfNull(stream);
        additionallyRetainedBytes = 0L;
        var effective = options ?? new OfficeRasterDecodeOptions();
        effective.Validate();
        long originalPosition = stream.CanSeek ? stream.Position : 0L;
        try {
            if (!OfficeBoundedStreamReader.TryRead(stream, effective.MaxEncodedBytes,
                    effective.CancellationToken, out byte[] bytes, out additionallyRetainedBytes, out bool exceedsLimit)) {
                if (exceedsLimit) throw OfficeBoundedStreamReader.EncodedLimitExceeded(effective.MaxEncodedBytes);
                throw new InvalidDataException("Encoded image input is empty, incomplete, or exceeds the memory limit.");
            }
            if (stream is MemoryStream memory && memory.TryGetBuffer(out ArraySegment<byte> buffer) &&
                ReferenceEquals(buffer.Array, bytes)) {
                if (!OfficeBoundedStreamReader.IsMemoryCopyWithinLimit(bytes.LongLength, bytes.LongLength)) {
                    throw new InvalidDataException("Encoded image copy exceeds the managed working-memory limit.");
                }
                additionallyRetainedBytes = bytes.LongLength;
                var owned = new byte[bytes.Length];
                const int chunkSize = 64 * 1024;
                for (int offset = 0; offset < bytes.Length; offset += chunkSize) {
                    effective.CancellationToken.ThrowIfCancellationRequested();
                    Buffer.BlockCopy(bytes, offset, owned, offset, Math.Min(chunkSize, bytes.Length - offset));
                }
                return owned;
            }
            effective.CancellationToken.ThrowIfCancellationRequested();
            return bytes;
        } finally {
            if (stream.CanSeek) {
                stream.Position = originalPosition;
            }
        }
    }
}
