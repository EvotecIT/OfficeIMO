using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Reader.Word;

internal static class WordImageAssets {
    private const string Svg = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";

    internal static IReadOnlyList<OfficeDocumentAsset> Collect(WordDocument document, string sourceName,
        ReaderOptions options, bool includeNotes, WordPicturePlaces places, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var images = new ReaderImageAssets(sourceName, ReaderInputKind.Word, options);
        if (WordPackageView.For(document).Main is WordPartView main) {
            var visited = new HashSet<WordPartView>();
            CollectParts(main, images, visited, includeNotes, places, cancellationToken);
        }
        return images.Results;
    }

    private static void CollectParts(WordPartView container, ReaderImageAssets images, HashSet<WordPartView> visited,
        bool includeNotes, WordPicturePlaces places, CancellationToken cancellationToken) {
        if (!visited.Add(container)) return;
        foreach (WordPartRelationship relationship in container.Relationships) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!includeNotes && relationship.Type is WordPackageView.FootnotesRelationshipType or WordPackageView.EndnotesRelationshipType) continue;
            WordPartView? part = container.GetPartById(relationship.Id);
            if (part == null) continue;
            if (relationship.Type == WordPackageView.ImageRelationshipType) {
                ReadPlacements(container.Root, part, relationship.Id, images, places, cancellationToken);
            } else {
                CollectParts(part, images, visited, includeNotes, places, cancellationToken);
            }
        }
    }

    private static void ReadPlacements(OfficeXmlNode root, WordPartView image, string relationship, ReaderImageAssets images,
        WordPicturePlaces places, CancellationToken cancellationToken) {
        if (image.ContentType is not string contentType) return;
        var uri = new Uri(image.PartName, UriKind.Relative);
        var placements = new List<(string? AltText, string? Title, OfficeImageSourceCrop Crop, OfficeXmlNode Node)>();
        var vmlPlacements = new List<(OfficeImageSourceCrop Crop, OfficeXmlNode Node)>();
        var crops = new HashSet<(double, double, double, double)>();
        foreach (OfficeXmlNode node in WordMarkupSelection.Descendants(root)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (IsVmlImageReference(node, relationship)) {
                // References that show the same part share one asset.
                OfficeImageSourceCrop part = ReadVmlCrop(node);
                if (crops.Add(part.ToTuple())) vmlPlacements.Add((part, node));
                images.CheckPlacementCount(vmlPlacements.Count, relationship);
            }
            if (!IsDrawingImageReference(node, relationship)) continue;
            images.CheckPlacementCount(placements.Count + 1, relationship);
            OfficeXmlNode position = node.AncestorOrSelf(Wp, "inline");
            if (position.IsNone) position = node.AncestorOrSelf(Wp, "anchor");
            OfficeXmlNode drawing = WordMarkupSelection.Child(position, Wp, "docPr");
            OfficeXmlNode picture = WordMarkupSelection.Child(
                WordMarkupSelection.Child(node.AncestorOrSelf(Pic, "pic"), Pic, "nvPicPr"), Pic, "cNvPr");
            OfficeXmlNode crop = WordMarkupSelection.Child(node.Parent, A, "srcRect");
            placements.Add((drawing.Attribute("descr") ?? picture.Attribute("descr"),
                drawing.Attribute("title") ?? picture.Attribute("title"),
                ReaderRecognitionImage.ReadCrop(crop.Attribute("l"), crop.Attribute("t"), crop.Attribute("r"), crop.Attribute("b")), node));
        }
        crops = new HashSet<(double, double, double, double)>(placements.Select(static placement => placement.Crop.ToTuple()));
        foreach ((OfficeImageSourceCrop crop, OfficeXmlNode node) in vmlPlacements) {
            if (!crops.Contains(crop.ToTuple())) placements.Add((null, null, crop, node));
        }
        if (placements.Count == 0) {
            // Retain relationship-only assets. An image referenced
            // only by ignored markup is neither a visible placement nor an orphan.
            if (HasImageReference(root, relationship, cancellationToken)) return;
            placements.Add((null, null, default, default));
        }
        images.CheckPlacementCount(placements.Count, relationship);
        foreach ((string? altText, string? title, OfficeImageSourceCrop crop, OfficeXmlNode node) in placements) {
            OfficeDocumentAsset asset = images.Add(uri, contentType, relationship, () => image.Package.OpenPartContent(image, cancellationToken), altText, title, crop);
            if (node.Exists) places.AddPicture(node, asset.Location);
        }
    }

    private static OfficeImageSourceCrop ReadVmlCrop(OfficeXmlNode image) {
        return ReaderRecognitionImage.ReadVisiblePart(Read("cropleft"), Read("croptop"), Read("cropright"), Read("cropbottom"));

        double Read(string name) => image.Attribute(name) is string text && WordVmlImageGeometry.TryReadFraction(text, out double value) ? value : 0D;
    }

    private static bool HasImageReference(OfficeXmlNode root, string relationship, CancellationToken cancellationToken) {
        foreach (OfficeXmlNode node in root.DescendantElements()) {
            cancellationToken.ThrowIfCancellationRequested();
            if (IsDrawingImageReference(node, relationship) || IsVmlImageReference(node, relationship) ||
                node.Is(Svg, "svgBlip") && node.Attribute(R, "embed") == relationship) return true;
        }
        return false;
    }

    private static bool IsDrawingImageReference(OfficeXmlNode node, string relationship) =>
        node.Is(A, "blip") && (node.Attribute(R, "embed") == relationship || node.Attribute(R, "link") == relationship);

    private static bool IsVmlImageReference(OfficeXmlNode node, string relationship) =>
        node.NamespaceId == V && (node.Attribute(R, "id") == relationship || node.Attribute(O, "relid") == relationship);
}
