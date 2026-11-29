using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Reader;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using DPic = DocumentFormat.OpenXml.Drawing.Pictures;

namespace OfficeIMO.Reader.FormatInternals;

internal static class OpenXmlImageAssetCollector {
    internal static IReadOnlyList<OfficeDocumentAsset> CollectPowerPoint(
        PresentationDocument document, string sourceName, ReaderOptions opt, bool includeNotes,
        bool includeHiddenShapes, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var images = new ReaderImageAssets(sourceName, ReaderInputKind.PowerPoint, opt);
        PresentationPart? presentationPart = document.PresentationPart;
        if (presentationPart?.Presentation?.SlideIdList == null) return images.Results;

        int slideNumber = 0;
        foreach (SlideId slideId in presentationPart.Presentation.SlideIdList.Elements<SlideId>()) {
            cancellationToken.ThrowIfCancellationRequested();
            slideNumber++;
            string? relationshipId = slideId.RelationshipId?.Value;
            if (string.IsNullOrWhiteSpace(relationshipId)) continue;
            if (presentationPart.GetPartById(relationshipId!) is not SlidePart slidePart) continue;
            var visitedParts = new HashSet<Uri>();
            var placements = new HashSet<(Uri, string, int)>();
            CollectImageParts(slidePart, slideNumber, images, visitedParts, placements, includeNotes,
                includeHiddenShapes, cancellationToken);
        }
        return images.Results;
    }

    private static void CollectImageParts(OpenXmlPart container, int slideNumber, ReaderImageAssets images,
        HashSet<Uri> visitedParts, HashSet<(Uri, string, int)> seenPlacements, bool includeNotes,
        bool includeHiddenShapes, CancellationToken cancellationToken) {
        foreach (IdPartPair pair in container.Parts) {
            cancellationToken.ThrowIfCancellationRequested();
            if (pair.OpenXmlPart is ImagePart image) {
                IReadOnlyList<OpenXmlImageAssetMetadata>? placements = ResolveOpenXmlImageMetadataPlacements(container, pair.RelationshipId, images);
                int placementCount = placements?.Count ?? 1;
                images.CheckPlacementCount(placementCount, pair.RelationshipId);
                for (int index = 0; index < placementCount; index++) {
                    OpenXmlImageAssetMetadata? metadata = placements?[index];
                    if ((!includeHiddenShapes && metadata?.Hidden == true) ||
                        !seenPlacements.Add((container.Uri, pair.RelationshipId, index))) continue;
                    images.Add(image.Uri, image.ContentType, pair.RelationshipId,
                        () => image.GetStream(FileMode.Open, FileAccess.Read), metadata?.AltText, metadata?.Title,
                        slideNumber: slideNumber);
                }
            } else if ((includeNotes || pair.OpenXmlPart is not NotesSlidePart) && visitedParts.Add(pair.OpenXmlPart.Uri)) {
                CollectImageParts(pair.OpenXmlPart, slideNumber, images, visitedParts, seenPlacements, includeNotes,
                    includeHiddenShapes, cancellationToken);
            }
        }
    }

    private sealed class OpenXmlImageAssetMetadata {
        public string? AltText { get; set; }
        public string? Title { get; set; }
        public bool Hidden { get; set; }
    }

    private static IReadOnlyList<OpenXmlImageAssetMetadata>? ResolveOpenXmlImageMetadataPlacements(OpenXmlPartContainer container, string relationshipId, ReaderImageAssets images) {
        OpenXmlPartRootElement? root = (container as OpenXmlPart)?.RootElement;
        if (root == null) {
            return null;
        }

        List<OpenXmlImageAssetMetadata>? placements = null;
        foreach (A.Blip blip in root.Descendants<A.Blip>()) {
            if (!string.Equals(blip.Embed?.Value, relationshipId, StringComparison.Ordinal) &&
                !string.Equals(blip.Link?.Value, relationshipId, StringComparison.Ordinal)) {
                continue;
            }

            placements ??= new List<OpenXmlImageAssetMetadata>();
            images.CheckPlacementCount(placements.Count + 1, relationshipId);
            placements.Add(ResolveOpenXmlImageMetadata(blip));
        }

        return placements == null || placements.Count == 0 ? null : placements;
    }

    private static OpenXmlImageAssetMetadata ResolveOpenXmlImageMetadata(A.Blip blip) {
        DW.DocProperties? wordProperties = blip.Ancestors<DW.Inline>().FirstOrDefault()?.DocProperties
            ?? blip.Ancestors<DW.Anchor>().FirstOrDefault()?.GetFirstChild<DW.DocProperties>();
        DPic.NonVisualDrawingProperties? drawingProperties = blip.Ancestors<DPic.Picture>().FirstOrDefault()?.NonVisualPictureProperties?.NonVisualDrawingProperties;
        NonVisualDrawingProperties? presentationProperties = blip.Ancestors()
            .Select(GetPowerPointNonVisualDrawingProperties)
            .FirstOrDefault(static properties => properties != null);

        return new OpenXmlImageAssetMetadata {
            AltText = ReaderImageAssets.OptionalText(
                wordProperties?.Description?.Value ??
                drawingProperties?.Description?.Value ??
                presentationProperties?.Description?.Value),
            Title = ReaderImageAssets.OptionalText(
                wordProperties?.Title?.Value ??
                drawingProperties?.Title?.Value ??
                presentationProperties?.Title?.Value),
            Hidden = IsPowerPointImageHidden(blip)
        };
    }

    private static bool IsPowerPointImageHidden(A.Blip blip) {
        return blip.Ancestors()
            .Select(GetPowerPointNonVisualDrawingProperties)
            .Any(static properties => properties?.Hidden?.Value == true);
    }

    private static NonVisualDrawingProperties? GetPowerPointNonVisualDrawingProperties(OpenXmlElement element) {
        return element switch {
            Shape shape => shape.NonVisualShapeProperties?.NonVisualDrawingProperties,
            ConnectionShape connection => connection.NonVisualConnectionShapeProperties?.NonVisualDrawingProperties,
            DocumentFormat.OpenXml.Presentation.Picture picture => picture.NonVisualPictureProperties?.NonVisualDrawingProperties,
            GraphicFrame frame => frame.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties,
            GroupShape group => group.NonVisualGroupShapeProperties?.NonVisualDrawingProperties,
            _ => null
        };
    }

}
