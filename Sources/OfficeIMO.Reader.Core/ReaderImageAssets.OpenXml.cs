using System.Globalization;

namespace OfficeIMO.Reader;

/// <summary>Builds reader assets and applies the shared Open XML image budgets. Pictures over a budget are left out and
/// counted, so the text and the other pictures of the document are still read.</summary>
internal sealed class ReaderImageAssets {
    private readonly string _sourceName;
    private readonly ReaderInputKind _kind;
    private readonly ReaderOptions _options;
    private readonly List<OfficeDocumentAsset> _assets = new();
    private readonly Dictionary<Uri, Payload> _payloads = new();
    private long _totalBytes;
    private int _placementsLeftOut, _picturesLeftOut, _payloadsTooLarge, _payloadsOverTotal;

    internal ReaderImageAssets(string sourceName, ReaderInputKind kind, ReaderOptions options) {
        _sourceName = sourceName;
        _kind = kind;
        _options = options;
    }

    internal IReadOnlyList<OfficeDocumentAsset> Results => _assets;

    /// <summary>Keeps the first placements of a picture that is shown more often than the limit allows.</summary>
    internal void TrimPlacements<T>(List<T> placements) {
        if (_options.MaxOpenXmlImagePlacementsPerRelationship is not int configured) return;
        int maximum = Math.Max(0, configured);
        if (placements.Count <= maximum) return;
        _placementsLeftOut += placements.Count - maximum;
        placements.RemoveRange(maximum, placements.Count - maximum);
    }

    /// <summary>Adds a warning to the result for each limit that left something out.</summary>
    internal OfficeDocumentReadResult Report(OfficeDocumentReadResult result) {
        var diagnostics = new List<OfficeDocumentDiagnostic>();
        Report(nameof(ReaderOptions.MaxOpenXmlImageAssets), _options.MaxOpenXmlImageAssets, _picturesLeftOut,
            "The document shows more pictures than were listed");
        Report(nameof(ReaderOptions.MaxOpenXmlImagePlacementsPerRelationship), _options.MaxOpenXmlImagePlacementsPerRelationship, _placementsLeftOut,
            "One picture is shown more often than was listed");
        Report(nameof(ReaderOptions.MaxOpenXmlImageAssetBytes), _options.MaxOpenXmlImageAssetBytes, _payloadsTooLarge,
            "Large pictures are listed without their content");
        Report(nameof(ReaderOptions.MaxOpenXmlImageTotalAssetBytes), _options.MaxOpenXmlImageTotalAssetBytes, _payloadsOverTotal,
            "Pictures beyond the combined size are listed without their content");
        if (diagnostics.Count > 0) result.Diagnostics = (result.Diagnostics ?? Array.Empty<OfficeDocumentDiagnostic>()).Concat(diagnostics).ToArray();
        return result;

        void Report(string limit, long? maximum, int affected, string message) {
            if (affected == 0) return;
            string value = maximum.GetValueOrDefault().ToString(CultureInfo.InvariantCulture);
            string count = affected.ToString(CultureInfo.InvariantCulture);
            diagnostics.Add(new OfficeDocumentDiagnostic {
                Severity = OfficeDiagnosticSeverity.Warning,
                Category = OfficeDocumentDiagnosticCategory.Limit,
                Code = "reader.image-limit",
                Message = $"{message}: {limit} ({value}) affected {count}. The text is complete. Raise {limit} in the reader options to include them.",
                IsRecoverable = true,
                Location = new ReaderLocation { Path = _sourceName },
                Attributes = new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["limit"] = limit, ["maximum"] = value, ["affected"] = count
                }
            });
        }
    }

    /// <summary>Adds a picture, or returns null when the document already has the largest number of them.</summary>
    internal OfficeDocumentAsset? Add(Uri partName, string? contentType, string relationshipId, Func<Stream> openRead,
        string? altText, string? title, OfficeImageSourceCrop crop, int? slideNumber = null, int? sheetNumber = null, string? sheetName = null) {
        if (_options.MaxOpenXmlImageAssets is int max && _assets.Count >= max) {
            _picturesLeftOut++;
            return null;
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
            Length = payload.Bytes?.Length,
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

    private Payload ReadPayload(Uri partName, string? contentType, Func<Stream> openRead) {
        if (_payloads.TryGetValue(partName, out Payload? existing)) return existing;
        long single = Math.Max(0, _options.MaxOpenXmlImageAssetBytes ?? long.MaxValue);
        long remaining = Math.Max(0, (_options.MaxOpenXmlImageTotalAssetBytes ?? long.MaxValue) - _totalBytes);
        using Stream source = openRead();
        if (CopyPayload(source, Math.Min(single, remaining)) is not byte[] bytes) {
            if (single <= remaining) _payloadsTooLarge++; else _payloadsOverTotal++;
            var omitted = new Payload(null, null, Extension(contentType, partName), null, null);
            _payloads.Add(partName, omitted);
            return omitted;
        }
        _totalBytes += bytes.LongLength;
        bool hasSize = OfficeDocumentImageDimensions.TryReadPixelDimensions(bytes, contentType, out int width, out int height);
        var payload = new Payload(bytes, OfficeDocumentAssetHash.ComputeSha256Hex(bytes), Extension(contentType, partName),
            hasSize ? width : null, hasSize ? height : null);
        _payloads.Add(partName, payload);
        return payload;
    }

    private static byte[]? CopyPayload(Stream source, long maximum) {
        if (source.CanSeek && source.Length - source.Position > maximum) return null;
        using var memory = new MemoryStream();
        var buffer = new byte[81920];
        int read;
        while ((read = source.Read(buffer, 0, buffer.Length)) != 0) {
            if (memory.Length + read > maximum) return null;
            memory.Write(buffer, 0, read);
        }
        return memory.ToArray();
    }

    private static string? Extension(string? contentType, Uri partName) => contentType?.Trim().ToLowerInvariant() switch {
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

    private sealed record Payload(byte[]? Bytes, string? Hash, string? Extension, int? Width, int? Height);
}
