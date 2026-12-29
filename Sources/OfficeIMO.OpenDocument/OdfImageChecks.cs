using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

/// <summary>
/// The pictures already checked for one document. Each picture is decoded once, however often it is used, and a conversion
/// decodes only as much as the pictures account for by their size. A picture beyond that is taken by its header.
/// </summary>
internal sealed class OdfImageChecks {
    private const long BasePixels = 100_000_000L;
    // Photographs and screenshots hold fewer pixels for each stored byte.
    private const long PixelsPerByte = 32L;
    private readonly Dictionary<string, OfficeImageFormat> _formats = new(StringComparer.Ordinal);
    private long _bytes;
    private long _pixels;

    internal static string Hash(byte[] data) {
        using var algorithm = System.Security.Cryptography.SHA256.Create();
        return BitConverter.ToString(algorithm.ComputeHash(data)).Replace("-", string.Empty).ToLowerInvariant();
    }

    internal bool TryGetFormat(string hash, out OfficeImageFormat format) => _formats.TryGetValue(hash, out format) && format != OfficeImageFormat.Unknown;

    internal void Remember(string hash, OfficeImageFormat format) => _formats[hash] = format;

    /// <summary>Finds the name under which a picture of another document can be stored, or false when it is damaged or of another format.</summary>
    internal bool TryResolveFileName(byte[]? data, string? fileName, out string storedFileName) {
        storedFileName = string.Empty;
        if (data == null || !OfficeRasterGuards.IsEncodedPayloadWithinLimits(data.Length)) return false;
        string hash = Hash(data);
        if (!_formats.TryGetValue(hash, out OfficeImageFormat format)) {
            format = Check(data, fileName);
            Remember(hash, format);
        }
        if (!OdfImageFormats.TryGetExtension(format, out string extension)) return false;
        storedFileName = "image" + extension;
        return true;
    }

    private OfficeImageFormat Check(byte[] data, string? fileName) {
        if (!OfficeImageReader.TryIdentifyByContent(data, fileName, out OfficeImageInfo info)) return OfficeImageFormat.Unknown;
        // Finding out that this is SVG already read all of it.
        if (info.Format == OfficeImageFormat.Svg) return info.Format;
        long pixels = (long)info.Width * info.Height;
        if (pixels <= 0) return OfficeImageFormat.Unknown;
        _bytes += data.LongLength;
        if (pixels > BasePixels + _bytes * PixelsPerByte - _pixels) return info.Format;
        _pixels += pixels;
        return OfficeImageReader.TryValidateContent(data, fileName, out info) ? info.Format : OfficeImageFormat.Unknown;
    }
}
