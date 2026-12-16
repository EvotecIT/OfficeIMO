using OfficeIMO.Drawing;

namespace OfficeIMO;

public static partial class OfficeImageReader {
    /// <summary>Decodes and validates a bounded base64 PNG, JPEG or SVG data URI.</summary>
    /// <remarks>Rejects unsupported MIME types, malformed or oversized payloads, and content that does not match the declared MIME type.</remarks>
    public static bool TryReadBase64DataUri(string? source, long maxImageBytes,
        out byte[] bytes, out OfficeImageInfo info) {
        bytes = Array.Empty<byte>();
        info = new OfficeImageInfo(OfficeImageFormat.Unknown, 0, 0);
        if (source == null || maxImageBytes < 0
            || !source.StartsWith("data:", StringComparison.OrdinalIgnoreCase)) return false;
        int comma = source.IndexOf(',');
        if (comma < 0) return false;
        string metadata = source.Substring(5, comma - 5);
        string mime;
        if (string.Equals(metadata, "image/png;base64", StringComparison.OrdinalIgnoreCase)) mime = "image/png";
        else if (string.Equals(metadata, "image/jpeg;base64", StringComparison.OrdinalIgnoreCase)) mime = "image/jpeg";
        else if (string.Equals(metadata, "image/svg+xml;base64", StringComparison.OrdinalIgnoreCase)) mime = "image/svg+xml";
        else return false;
        long payloadLength = source.Length - comma - 1L;
        // Four encoded characters represent at most three bytes, with up to two padding bytes.
        if ((payloadLength + 3L) / 4L * 3L - 2L > maxImageBytes) return false;
        try {
            bytes = OfficeIMO.Core.Internal.OfficeBase64.FromBase64String(source, comma + 1);
        } catch (FormatException) {
            return false;
        }
        if (bytes.LongLength > maxImageBytes
            || !TryValidateContent(bytes, null, out info)
            || !string.Equals(info.ContentType, mime, StringComparison.OrdinalIgnoreCase)) {
            bytes = Array.Empty<byte>();
            return false;
        }
        return true;
    }
}
