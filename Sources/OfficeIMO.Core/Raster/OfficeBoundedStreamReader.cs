using System.Reflection;

namespace OfficeIMO.Drawing;

internal static class OfficeBoundedStreamReader {
    private static readonly FieldInfo? MemoryStreamBufferField =
        typeof(MemoryStream).GetField("_buffer", BindingFlags.Instance | BindingFlags.NonPublic) ??
        typeof(MemoryStream).GetField("m_buffer", BindingFlags.Instance | BindingFlags.NonPublic);

    internal static bool TryRead(
        Stream stream,
        int maximumBytes,
        CancellationToken cancellationToken,
        out byte[] bytes) =>
        TryRead(stream, maximumBytes, cancellationToken, out bytes, out _);

    internal static bool TryRead(
        Stream stream,
        int maximumBytes,
        CancellationToken cancellationToken,
        out byte[] bytes,
        out long retainedManagedBytes) =>
        TryRead(stream, maximumBytes, cancellationToken, out bytes, out retainedManagedBytes, out _);

    /// <summary>Reads the rest of a stream, telling an input longer than <paramref name="maximumBytes"/> apart from an unreadable one.</summary>
    internal static bool TryRead(
        Stream stream,
        int maximumBytes,
        CancellationToken cancellationToken,
        out byte[] bytes,
        out long retainedManagedBytes,
        out bool exceedsLimit) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("The source stream must be readable.", nameof(stream));
        if (maximumBytes < 1 || maximumBytes > OfficeRasterGuards.MaxEncodedBytes) {
            throw new ArgumentOutOfRangeException(nameof(maximumBytes));
        }

        bytes = Array.Empty<byte>();
        retainedManagedBytes = 0L;
        exceedsLimit = false;
        cancellationToken.ThrowIfCancellationRequested();
        if (stream.CanSeek) {
            exceedsLimit = IsOverLimit(stream, maximumBytes);
            return TryPrepareSeekableRead(stream, maximumBytes, out bytes, out retainedManagedBytes, out bool borrowed)
                && (borrowed || TryReadExact(stream, bytes, cancellationToken));
        }

        using var buffer = new MemoryStream(Math.Min(maximumBytes, 64 * 1024));
        var chunk = new byte[16 * 1024];
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int remaining = maximumBytes - checked((int)buffer.Length);
            int read = stream.Read(chunk, 0, Math.Min(chunk.Length, remaining + 1));
            if (read <= 0) break;
            if (!TryAppend(buffer, chunk, read, maximumBytes)) {
                exceedsLimit = true;
                return false;
            }
        }
        return TryFinish(buffer, cancellationToken, out bytes);
    }

    internal static bool TryPrepareSeekableRead(Stream stream, int maximumBytes, out byte[] bytes, out long retainedManagedBytes, out bool borrowed) {
        bytes = Array.Empty<byte>();
        retainedManagedBytes = 0L;
        borrowed = false;
        long remaining = stream.Length - stream.Position;
        if (remaining <= 0L || remaining > maximumBytes) return false;
        if (stream is MemoryStream memoryStream) {
            if (TryBorrowFullBuffer(memoryStream, remaining, out bytes)) {
                borrowed = true;
                return true;
            }
            if (!TryGetRetainedMemoryStreamBytes(memoryStream, out retainedManagedBytes) ||
                !IsMemoryCopyWithinLimit(retainedManagedBytes, remaining)) return false;
        }
        bytes = new byte[(int)remaining];
        return true;
    }

    internal static bool IsOverLimit(Stream seekable, int maximumBytes) => seekable.Length - seekable.Position > maximumBytes;

    internal static OfficeLimitExceededException EncodedLimitExceeded(int maximumBytes) =>
        new OfficeLimitExceededException(OfficeLimitOwners.Office, nameof(OfficeRasterDecodeOptions.MaxEncodedBytes), maximumBytes,
            message: "The encoded image is larger than MaxEncodedBytes.");

    internal static bool TryAppend(MemoryStream buffer, byte[] chunk, int read, int maximumBytes) {
        if (read > maximumBytes - buffer.Length) return false;
        int requiredCapacity = checked((int)buffer.Length + read);
        if (requiredCapacity > buffer.Capacity) {
            int doubledCapacity = checked(buffer.Capacity * 2);
            buffer.Capacity = Math.Min(maximumBytes, Math.Max(requiredCapacity, doubledCapacity));
        }
        buffer.Write(chunk, 0, read);
        return true;
    }

    internal static bool TryFinish(MemoryStream buffer, CancellationToken cancellationToken, out byte[] bytes) {
        bytes = Array.Empty<byte>();
        if (buffer.Length == 0L) return false;
        byte[] retainedBuffer = buffer.GetBuffer();
        int payloadLength = checked((int)buffer.Length);
        if (payloadLength == retainedBuffer.Length) {
            bytes = retainedBuffer;
            return true;
        }
        if (!IsMemoryCopyWithinLimit(retainedBuffer.LongLength, payloadLength)) return false;
        bytes = new byte[payloadLength];
        CopyWithCancellation(retainedBuffer, bytes, cancellationToken);
        return true;
    }

    internal static bool IsMemoryCopyWithinLimit(long retainedBufferBytes, long payloadBytes) {
        if (retainedBufferBytes < 0L || payloadBytes < 0L || payloadBytes > retainedBufferBytes) return false;
        try {
            return checked(retainedBufferBytes + 24L + payloadBytes + 24L) <=
                   OfficeRasterGuards.MaxDecodedBytes;
        } catch (OverflowException) {
            return false;
        }
    }

    internal static bool TryGetRetainedMemoryStreamBytes(
        MemoryStream stream,
        out long retainedStreamBytes) {
        if (stream.TryGetBuffer(out ArraySegment<byte> segment) && segment.Array != null) {
            retainedStreamBytes = segment.Array.LongLength;
            return true;
        }
        if (MemoryStreamBufferField?.GetValue(stream) is byte[] hiddenBuffer) {
            retainedStreamBytes = hiddenBuffer.LongLength;
            return true;
        }
        retainedStreamBytes = 0L;
        return stream.Capacity == 0;
    }

    private static bool TryBorrowFullBuffer(
        MemoryStream stream,
        long remaining,
        out byte[] bytes) {
        bytes = Array.Empty<byte>();
        if (stream.Position != 0L || remaining != stream.Length || remaining > int.MaxValue ||
            !stream.TryGetBuffer(out ArraySegment<byte> segment) || segment.Array == null ||
            segment.Offset != 0 || segment.Count != remaining || segment.Array.LongLength != remaining) {
            return false;
        }
        bytes = segment.Array;
        stream.Position = stream.Length;
        return true;
    }

    private static void CopyWithCancellation(
        byte[] source,
        byte[] destination,
        CancellationToken cancellationToken) {
        const int copyChunkBytes = 64 * 1024;
        int offset = 0;
        while (offset < destination.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(copyChunkBytes, destination.Length - offset);
            Buffer.BlockCopy(source, offset, destination, offset, count);
            offset += count;
        }
    }

    private static bool TryReadExact(Stream stream, byte[] bytes, CancellationToken cancellationToken) {
        int offset = 0;
        while (offset < bytes.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = stream.Read(bytes, offset, bytes.Length - offset);
            if (read <= 0) return false;
            offset += read;
        }
        return true;
    }
}

