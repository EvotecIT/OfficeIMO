using OfficeIMO.OneNote;

namespace OfficeIMO.Reader.OneNote;

internal static partial class OneNoteReaderAdapter {

    private static string? ComputePayloadHash(OneNoteBinaryPayload payload, long maxBytes) {
        if (payload.Length.HasValue && payload.Length.Value > maxBytes) return null;
        using (Stream stream = payload.OpenRead()) return ComputeHashBounded(stream, maxBytes);
    }

    private static string? ComputeHashBounded(Stream stream, long maxBytes) {
        using (var sha = SHA256.Create()) {
            var buffer = new byte[64 * 1024];
            long total = 0;
            while (true) {
                int read = stream.Read(buffer, 0, buffer.Length);
                if (read == 0) break;
                total += read;
                if (total > maxBytes) return null;
                sha.TransformBlock(buffer, 0, read, null, 0);
            }
            sha.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
            return ToHex(sha.Hash!);
        }
    }

    private static string ToHex(byte[] bytes) {
        var builder = new StringBuilder(bytes.Length * 2);
        foreach (byte value in bytes) builder.Append(value.ToString("x2", CultureInfo.InvariantCulture));
        return builder.ToString();
    }
}
