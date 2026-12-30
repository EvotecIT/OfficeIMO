using System.Globalization;

namespace OfficeIMO.Reader;

/// <summary>Builds reader assets and applies the shared Open XML image budgets.</summary>
internal sealed class ReaderImageAssets {
    private readonly string _sourceName;
    private readonly ReaderInputKind _kind;
    private readonly ReaderOptions _options;
    private readonly List<OfficeDocumentAsset> _assets = new();
    private readonly Dictionary<Uri, Payload> _payloads = new();
    private long _totalBytes;

    internal ReaderImageAssets(string sourceName, ReaderInputKind kind, ReaderOptions options) {
        _sourceName = sourceName;
        _kind = kind;
        _options = options;
    }

    internal IReadOnlyList<OfficeDocumentAsset> Results => _assets;

    internal void CheckPlacementCount(int count, string relationshipId) {
        if (_options.MaxOpenXmlImagePlacementsPerRelationship is int max && count > max) {
            throw ReaderLimit.Document("MaxOpenXmlImagePlacementsPerRelationship", _options.MaxOpenXmlImagePlacementsPerRelationship, FormattableString.Invariant(
                $"OpenXML image relationship '{relationshipId}' exceeds MaxOpenXmlImagePlacementsPerRelationship ({count} > {max})."));
        }
    }

    internal OfficeDocumentAsset Add(Uri partName, string contentType, string relationshipId, Func<Stream> openRead,
        string? altText, string? title, OfficeImageSourceCrop crop, int? slideNumber = null, int? sheetNumber = null, string? sheetName = null) {
        if (_options.MaxOpenXmlImageAssets is int max && _assets.Count >= max) {
            throw ReaderLimit.Document("MaxOpenXmlImageAssets", _options.MaxOpenXmlImageAssets, FormattableString.Invariant(
                $"OpenXML image asset extraction exceeds MaxOpenXmlImageAssets ({_assets.Count + 1} > {max})."));
        }

        Payload payload = ReadPayload(partName, contentType, openRead);
        string stem = _kind.ToString().ToLowerInvariant();
        if (slideNumber.HasValue) stem += "-slide-" + slideNumber.Value.ToString("D4", CultureInfo.InvariantCulture);
        if (sheetNumber.HasValue) stem += "-sheet-" + sheetNumber.Value.ToString("D4", CultureInfo.InvariantCulture);
        string assetId = stem + "-image-" + _assets.Count.ToString("D4", CultureInfo.InvariantCulture);
        var asset = new OfficeDocumentAsset {
            Id = assetId,
            Kind = "image",
            MediaType = contentType,
            Extension = payload.Extension,
            FileName = OfficeDocumentAssetNaming.BuildFileName(assetId, payload.Extension),
            AltText = OptionalText(altText),
            Title = OptionalText(title),
            Width = payload.Width,
            Height = payload.Height,
            Crop = crop,
            Length = payload.Bytes.Length,
            PayloadHash = payload.Hash,
            PayloadBytes = payload.Bytes,
            SourceObjectId = relationshipId + "|" + partName,
            Location = new ReaderLocation {
                Path = _sourceName, Slide = slideNumber, Sheet = sheetName, SourceBlockKind = "image", BlockAnchor = assetId
            }
        };
        _assets.Add(asset);
        return asset;
    }

    internal static string? OptionalText(string? value) => string.IsNullOrWhiteSpace(value) ? null : value;

    private Payload ReadPayload(Uri partName, string contentType, Func<Stream> openRead) {
        if (_payloads.TryGetValue(partName, out Payload? existing)) return existing;
        using Stream source = openRead();
        byte[] bytes = CopyPayload(source, _options.MaxOpenXmlImageAssetBytes);
        long nextTotal = checked(_totalBytes + bytes.LongLength);
        if (_options.MaxOpenXmlImageTotalAssetBytes is long max && nextTotal > max) {
            throw ReaderLimit.Document("MaxOpenXmlImageTotalAssetBytes", _options.MaxOpenXmlImageTotalAssetBytes, FormattableString.Invariant(
                $"OpenXML image asset extraction exceeds MaxOpenXmlImageTotalAssetBytes ({nextTotal} > {max})."));
        }
        _totalBytes = nextTotal;
        bool hasSize = OfficeDocumentImageDimensions.TryReadPixelDimensions(bytes, contentType, out int width, out int height);
        var payload = new Payload(bytes, OfficeDocumentAssetHash.ComputeSha256Hex(bytes), Extension(contentType, partName),
            hasSize ? width : null, hasSize ? height : null);
        _payloads.Add(partName, payload);
        return payload;
    }

    private static byte[] CopyPayload(Stream source, long? maximum) {
        void Check(long length) {
            if (maximum.HasValue && length > maximum.Value) {
                throw ReaderLimit.Document("MaxOpenXmlImageAssetBytes", maximum.Value, FormattableString.Invariant(
                    $"OpenXML image asset exceeds MaxOpenXmlImageAssetBytes ({length} > {maximum.Value})."));
            }
        }

        if (source.CanSeek) Check(source.Length - source.Position);
        using var memory = new MemoryStream();
        var buffer = new byte[81920];
        int read;
        while ((read = source.Read(buffer, 0, buffer.Length)) != 0) {
            Check(memory.Length + read);
            memory.Write(buffer, 0, read);
        }
        return memory.ToArray();
    }

    private static string? Extension(string contentType, Uri partName) => contentType.Trim().ToLowerInvariant() switch {
        "image/png" => ".png",
        "image/jpeg" or "image/jpg" => ".jpg",
        "image/gif" => ".gif",
        "image/bmp" => ".bmp",
        "image/tiff" => ".tiff",
        "image/svg+xml" => ".svg",
        "image/x-emf" => ".emf",
        "image/x-wmf" => ".wmf",
        _ => OptionalText(Path.GetExtension(partName.ToString()))
    };

    private sealed record Payload(byte[] Bytes, string Hash, string? Extension, int? Width, int? Height);
}
