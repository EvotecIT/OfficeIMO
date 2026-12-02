using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Epub;
using static OfficeIMO.Mobi.Kf8Binary;

namespace OfficeIMO.Mobi;

internal sealed class Kf8Resources(EpubDocument book, long outputLimit, Action<string, string, string?> omit, CancellationToken token) {
    private readonly Dictionary<string, EpubResource> _source = book.Resources.GroupBy(item => item.Path, StringComparer.Ordinal)
        .ToDictionary(group => group.Key, group => group.First(), StringComparer.Ordinal);
    private readonly Dictionary<string, string?> _embedded = new(StringComparer.Ordinal);

    private long _resourceBytes;

    internal List<byte[]> Records { get; } = new();
    internal List<byte[]> Styles { get; } = new();
    internal int? Cover { get; private set; }
    internal int? Thumbnail { get; private set; }

    internal bool IsSvg(EpubReference reference) =>
        reference.ContainerPath is { } path && _source.TryGetValue(path, out EpubResource? resource) &&
        string.Equals(resource.MediaType, "image/svg+xml", StringComparison.OrdinalIgnoreCase);

    internal string? Embed(EpubReference reference, bool allowFont) {
        if (reference.ContainerPath is not { } path || reference.Query != null || reference.Fragment != null)
            return null;
        if (!_source.TryGetValue(path, out EpubResource? resource))
            return null;
        return Register(resource, allowFont);
    }

    private string? Register(EpubResource resource, bool allowFont) {
        string? mime = resource.MediaType?.ToLowerInvariant();
        bool font = mime is "font/ttf" or "font/otf" or "application/vnd.ms-opentype" or "application/font-sfnt" or
            "application/x-font-ttf" or "application/x-font-opentype" or "application/x-truetype-font";
        if (font && !allowFont) return null;
        if (_embedded.TryGetValue(resource.Path, out string? uri)) return uri;
        token.ThrowIfCancellationRequested();
        byte[]? data = resource.LengthBytes <= 8 * 1024 * 1024 ? resource.Data : null;
        if (data != null && font && OfficeFontMime(data) is { } fontMime) {
            mime = fontMime;
            data = FontRecord(data);
        } else if (data != null && EpubImportedPublication.TryReadRaster(data, null, token, out OfficeImageInfo image) &&
            image.MimeType is "image/png" or "image/jpeg" or "image/gif") {
            mime = image.MimeType;
        } else {
            _embedded.Add(resource.Path, null);
            return null;
        }
        AddRecord(data);
        string format = font ? mime == "font/otf" ? "application/x-font-opentype" : "application/x-font-ttf" : mime;
        uri = "kindle:embed:" + Base32(Records.Count, 4) + "?mime=" + format;
        _embedded.Add(resource.Path, uri);
        return uri;
    }

    internal string? FindStylesheet(EpubReference reference) {
        if (reference.ContainerPath is not { } path || reference.Query != null || reference.Fragment != null ||
            !_source.TryGetValue(path, out EpubResource? resource) || resource.MediaType != "text/css" || resource.Data is not { } data)
            return null;
        return MobiHeader.TryDecode(Utf8, data, out string css) ? css.TrimStart('\uFEFF') : null;
    }

    internal string AddStyle(string css) {
        if (Styles.Count == 255) throw new InvalidDataException("AZW3 supports up to 255 separate stylesheets.");
        Styles.Add(Utf8.GetBytes(css));
        return "kindle:flow:" + Base32(Styles.Count, 4) + "?mime=text/css";
    }

    internal void AddCover() {
        string? legacy = book.Metadata.FirstOrDefault(item =>
            string.Equals(item.LegacyName, "cover", StringComparison.OrdinalIgnoreCase))?.Value;
        EpubResource? cover = book.Resources.FirstOrDefault(item =>
            (item.Properties ?? "").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Contains("cover-image"))
            ?? book.Resources.FirstOrDefault(item => item.Id == legacy);
        if (cover == null) return;
        if (Register(cover, allowFont: false) == null || cover.Data is not { } bytes) {
            omit("AZW3_COVER_OMITTED", "The EPUB cover is unavailable in a supported raster format.", cover.Path);
            return;
        }
        Cover = Records.Count - 1;
        if (!OfficeRasterImageDecoder.TryDecode(bytes, new OfficeRasterDecodeOptions {
            MaximumDecodedPixels = 16_000_000, CancellationToken = token
        }, out OfficeRasterImage? raster, out _) || raster == null) {
            omit("AZW3_THUMBNAIL_OMITTED", "The EPUB cover could not be decoded to make a bounded thumbnail.", cover.Path);
            return;
        }

        double scale = Math.Min(1, Math.Min(160.0 / raster.Width, 240.0 / raster.Height));
        int width = Math.Max(1, (int)Math.Round(raster.Width * scale));
        int height = Math.Max(1, (int)Math.Round(raster.Height * scale));
        var thumbnail = OfficeRasterResampler.Resize(raster, width, height, OfficeRasterResamplingMode.Bilinear,
            OfficeRasterResamplingColorSpace.EncodedSrgb, token);
        Thumbnail = Records.Count;
        AddRecord(OfficeRasterImageEncoder.Encode(thumbnail, OfficeImageExportFormat.Jpeg, null, 1024 * 1024, token));
    }

    private void AddRecord(byte[] data) {
        if (Records.Count == 2000) throw new InvalidDataException("AZW3 supports up to 2,000 embedded resource records.");
        if (data.Length > outputLimit - _resourceBytes)
            throw OfficeOutputLimit.Create($"AZW3 embedded resources exceed the configured output limit of {outputLimit} bytes.");
        _resourceBytes += data.Length;
        Records.Add(data);
    }

    private static string? OfficeFontMime(byte[] data) {
        if (data.Length < 12) return null;
        if (PalmDatabase.HasSignature(data, "OTTO")) return "font/otf";
        if (PalmDatabase.U32(data, 0) == 0x00010000 || PalmDatabase.HasSignature(data, "true")) return "font/ttf";
        return null;
    }

    private static byte[] FontRecord(byte[] data) {
        // A KF8 FONT record can contain plain sfnt bytes. Compression and XOR flags are clear.
        byte[] record = Header("FONT", 24 + data.Length);
        Number(record, 4, data.Length);
        Number(record, 12, 24);
        Number(record, 20, 24);
        data.CopyTo(record, 24);
        return record;
    }
}
