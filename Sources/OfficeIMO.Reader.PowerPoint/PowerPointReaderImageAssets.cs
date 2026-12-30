using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using static OfficeIMO.Reader.OpenXmlImageAssetPayloads;

namespace OfficeIMO.Reader.PowerPoint;

internal static class PowerPointReaderImageAssets {
    internal static IReadOnlyList<OfficeDocumentAsset> Collect(PowerPointDocument deck, string sourceName,
        ReaderOptions options, ReaderPowerPointOptions powerPointOptions, CancellationToken cancellationToken) {
        var assets = new List<OfficeDocumentAsset>();
        var payloads = new Dictionary<Uri, OpenXmlImagePayload>();
        long totalBytes = 0;
        IReadOnlyList<PowerPointSlide> slides = deck.Slides;
        for (int index = 0; index < slides.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!powerPointOptions.IncludeHiddenSlides && slides[index].Hidden) continue;
            foreach (var (owner, relationshipId, image) in PowerPointImageAssets.Enumerate(
                slides[index].PartRef, powerPointOptions.IncludeSpeakerNotes, cancellationToken)) {
                var placements = new List<(string? Alt, string? Title, bool Hidden, OfficeXmlNode Crop)>();
                foreach (var placement in PowerPointImageAssets.Placements(owner, relationshipId)) {
                    EnsureOpenXmlImagePlacementCount(options, placements.Count + 1, relationshipId);
                    placements.Add(placement);
                }
                if (placements.Count == 0) {
                    EnsureOpenXmlImagePlacementCount(options, 1, relationshipId);
                    placements.Add(default);
                }
                foreach (var (alt, title, hidden, crop) in placements) {
                    if (hidden && !powerPointOptions.IncludeHiddenShapes) continue;
                    EnsureOpenXmlImageAssetCount(options, assets.Count + 1);
                    var uri = new Uri(image.Name, UriKind.Relative);
                    string? contentType = image.ContentType;
                    OpenXmlImagePayload payload = GetOpenXmlImagePayload(uri, contentType,
                        () => image.OpenContentStream(cancellationToken), options, payloads, ref totalBytes);
                    string assetId = "powerpoint-slide-" + (index + 1).ToString("D4", CultureInfo.InvariantCulture)
                        + "-image-" + assets.Count.ToString("D4", CultureInfo.InvariantCulture);
                    assets.Add(new OfficeDocumentAsset {
                        Id = assetId,
                        Kind = "image",
                        MediaType = contentType,
                        Extension = payload.Extension,
                        FileName = OfficeDocumentAssetNaming.BuildFileName(assetId, payload.Extension),
                        AltText = alt,
                        Title = title,
                        Width = payload.Width,
                        Height = payload.Height,
                        Crop = ReaderRecognitionImage.ReadCrop(crop.Int32Attribute("l"), crop.Int32Attribute("t"), crop.Int32Attribute("r"), crop.Int32Attribute("b")),
                        Length = payload.Bytes.Length,
                        PayloadHash = payload.Hash,
                        PayloadBytes = payload.Bytes,
                        SourceObjectId = relationshipId + "|" + uri,
                        Location = new ReaderLocation {
                            Path = sourceName, Slide = index + 1, SourceBlockKind = "image", BlockAnchor = assetId
                        }
                    });
                }
            }
        }
        return assets.Count == 0 ? Array.Empty<OfficeDocumentAsset>() : assets;
    }
}
