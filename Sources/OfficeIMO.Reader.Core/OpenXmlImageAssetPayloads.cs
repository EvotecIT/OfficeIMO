using System.Globalization;

namespace OfficeIMO.Reader;

internal static class OpenXmlImageAssetPayloads {
    internal static OpenXmlImagePayload GetOpenXmlImagePayload(Uri uri, string? contentType, Func<Stream> open, ReaderOptions opt, Dictionary<Uri, OpenXmlImagePayload> payloadCache, ref long totalPayloadBytes) {
        if (payloadCache.TryGetValue(uri, out OpenXmlImagePayload? cached)) {
            return cached;
        }

        byte[] payload;
        using (Stream imageStream = open()) {
            payload = CopyOpenXmlImagePayload(imageStream, opt.MaxOpenXmlImageAssetBytes);
        }

        if (opt.MaxOpenXmlImageTotalAssetBytes.HasValue) {
            long nextTotal = checked(totalPayloadBytes + payload.LongLength);
            if (nextTotal > opt.MaxOpenXmlImageTotalAssetBytes.Value) {
                throw ReaderLimit.Document("MaxOpenXmlImageTotalAssetBytes", opt.MaxOpenXmlImageTotalAssetBytes, $"OpenXML image asset extraction exceeds MaxOpenXmlImageTotalAssetBytes ({nextTotal.ToString(CultureInfo.InvariantCulture)} > {opt.MaxOpenXmlImageTotalAssetBytes.Value.ToString(CultureInfo.InvariantCulture)}).");
            }

            totalPayloadBytes = nextTotal;
        } else {
            totalPayloadBytes = checked(totalPayloadBytes + payload.LongLength);
        }

        int? width = null;
        int? height = null;
        if (OfficeDocumentImageDimensions.TryReadPixelDimensions(payload, contentType, out int detectedWidth, out int detectedHeight)) {
            width = detectedWidth;
            height = detectedHeight;
        }

        var value = new OpenXmlImagePayload(
            payload,
            OfficeDocumentAssetHash.ComputeSha256Hex(payload),
            ResolveImageExtension(contentType, uri),
            width,
            height);
        payloadCache.Add(uri, value);
        return value;
    }

    private static byte[] CopyOpenXmlImagePayload(Stream imageStream, long? maxBytes) {
        if (maxBytes.HasValue && imageStream.CanSeek) {
            long remaining = imageStream.Length - imageStream.Position;
            if (remaining > maxBytes.Value) {
                throw ReaderLimit.Document("MaxOpenXmlImageAssetBytes", maxBytes.Value, $"OpenXML image asset exceeds MaxOpenXmlImageAssetBytes ({remaining.ToString(CultureInfo.InvariantCulture)} > {maxBytes.Value.ToString(CultureInfo.InvariantCulture)}).");
            }
        }

        using var memory = new MemoryStream();
        var buffer = new byte[81920];
        long total = 0;
        while (true) {
            int read = imageStream.Read(buffer, 0, buffer.Length);
            if (read == 0) {
                break;
            }

            total += read;
            if (maxBytes.HasValue && total > maxBytes.Value) {
                throw ReaderLimit.Document("MaxOpenXmlImageAssetBytes", maxBytes.Value, $"OpenXML image asset exceeds MaxOpenXmlImageAssetBytes ({total.ToString(CultureInfo.InvariantCulture)} > {maxBytes.Value.ToString(CultureInfo.InvariantCulture)}).");
            }

            memory.Write(buffer, 0, read);
        }

        return memory.ToArray();
    }

    internal static void EnsureOpenXmlImageAssetCount(ReaderOptions opt, int nextCount) {
        if (opt.MaxOpenXmlImageAssets.HasValue && nextCount > opt.MaxOpenXmlImageAssets.Value) {
            throw ReaderLimit.Document("MaxOpenXmlImageAssets", opt.MaxOpenXmlImageAssets, $"OpenXML image asset extraction exceeds MaxOpenXmlImageAssets ({nextCount.ToString(CultureInfo.InvariantCulture)} > {opt.MaxOpenXmlImageAssets.Value.ToString(CultureInfo.InvariantCulture)}).");
        }
    }

    internal static void EnsureOpenXmlImagePlacementCount(ReaderOptions opt, int count, string relationshipId) {
        if (opt.MaxOpenXmlImagePlacementsPerRelationship.HasValue && count > opt.MaxOpenXmlImagePlacementsPerRelationship.Value) {
            throw ReaderLimit.Document("MaxOpenXmlImagePlacementsPerRelationship", opt.MaxOpenXmlImagePlacementsPerRelationship, $"OpenXML image relationship '{relationshipId}' exceeds MaxOpenXmlImagePlacementsPerRelationship ({count.ToString(CultureInfo.InvariantCulture)} > {opt.MaxOpenXmlImagePlacementsPerRelationship.Value.ToString(CultureInfo.InvariantCulture)}).");
        }
    }

    internal sealed class OpenXmlImagePayload {
        internal OpenXmlImagePayload(byte[] bytes, string hash, string? extension, int? width, int? height) {
            Bytes = bytes;
            Hash = hash;
            Extension = extension;
            Width = width;
            Height = height;
        }

        internal byte[] Bytes { get; }
        internal string Hash { get; }
        internal string? Extension { get; }
        internal int? Width { get; }
        internal int? Height { get; }
    }

    private static string? ResolveImageExtension(string? contentType, Uri uri) {
        string? extension = contentType?.Trim().ToLowerInvariant() switch {
            "image/png" => ".png",
            "image/jpeg" => ".jpg",
            "image/jpg" => ".jpg",
            "image/gif" => ".gif",
            "image/bmp" => ".bmp",
            "image/tiff" => ".tiff",
            "image/svg+xml" => ".svg",
            "image/x-emf" => ".emf",
            "image/x-wmf" => ".wmf",
            _ => null
        };

        if (!string.IsNullOrWhiteSpace(extension)) {
            return extension;
        }

        string uriExtension = Path.GetExtension(uri.ToString());
        return string.IsNullOrWhiteSpace(uriExtension) ? null : uriExtension;
    }
}
