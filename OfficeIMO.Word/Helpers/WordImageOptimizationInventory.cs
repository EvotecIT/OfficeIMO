using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

/// <summary>Maps every embedded media part to its XML references and conservative source-pixel requirements.</summary>
internal sealed class WordImageOptimizationInventory {
    internal sealed class Media {
        internal Media(WordPartView part) => Part = part;
        internal WordPartView Part { get; }
        internal int References;
        internal int TargetWidth;
        internal int TargetHeight;
        internal bool UnknownPlacement;
    }

    internal readonly Dictionary<WordPartView, Media> Images = new();
    internal int ExternalReferences;

    internal static WordImageOptimizationInventory Build(WordPackageView package,
        WordImageOptimizationOptions options, CancellationToken token) {
        var result = new WordImageOptimizationInventory();
        WordPartView[] parts = package.EnumerateParts(options.MaxPackageParts).ToArray();
        foreach (WordPartView part in parts) {
            foreach (WordPartView image in part.Parts(WordPackageView.ImageRelationshipType))
                if ((image.SdkPart == null || WordPackageView.SdkIsImagePart(image.SdkPart)) && !result.Images.ContainsKey(image))
                    result.Images.Add(image, new Media(image));
        }

        foreach (WordPartView part in parts) {
            token.ThrowIfCancellationRequested();
            if (result.Images.ContainsKey(part) || part.ContentType?.EndsWith("xml", StringComparison.OrdinalIgnoreCase) != true) continue;
            var relationships = new Dictionary<string, Media>(StringComparer.Ordinal);
            var external = new HashSet<string>(StringComparer.Ordinal);
            foreach (WordPartRelationship link in part.Relationships) {
                if (link.Type != WordPackageView.ImageRelationshipType) continue;
                if (link.IsExternal) external.Add(link.Id);
                else if (part.GetPartById(link.Id) is { } image && result.Images.TryGetValue(image, out Media? media))
                    relationships[link.Id] = media;
            }
            if (relationships.Count == 0 && external.Count == 0) continue;
            OfficeXmlNode root = part.Root;
            if (root.IsNone) continue;
            // Keep references in inactive compatibility branches and in opaque objects reachable by another reader.
            foreach (OfficeXmlNode element in root.DescendantElements(excludeUnknownContent: false).Prepend(root)) {
                token.ThrowIfCancellationRequested();
                foreach (WordXmlAttribute attribute in WordXmlNodes.Attributes(element)) {
                    if (attribute.Value.Length == 0) continue;
                    if (attribute.NamespaceUri != OfficeXmlNamespaces.KnownUri(R) &&
                        !(attribute.LocalName == "relid" && attribute.NamespaceUri == OfficeXmlNamespaces.KnownUri(O))) continue;
                    if (external.Contains(attribute.Value)) { result.ExternalReferences++; continue; }
                    if (!relationships.TryGetValue(attribute.Value, out Media? media)) continue;
                    media.References++;
                    if (TryGetRequiredPixels(element, options.TargetDpi, out int width, out int height)) {
                        media.TargetWidth = Math.Max(media.TargetWidth, width);
                        media.TargetHeight = Math.Max(media.TargetHeight, height);
                    } else media.UnknownPlacement = true;
                }
            }
        }
        return result;
    }

    private static bool TryGetRequiredPixels(OfficeXmlNode reference, double dpi, out int width, out int height) {
        width = height = 0;
        double inchesWidth;
        double inchesHeight;
        double visibleWidth = 1, visibleHeight = 1;
        if (reference.Is(A, "blip") && reference.IsModelElement()) {
            OfficeXmlNode fill = reference.Parent;
            OfficeXmlNode picture = fill.Parent;
            if (!fill.Is(Pic, "blipFill") || !picture.Is(Pic, "pic") || !HasRecognizedPlacementAncestors(picture)) return false;
            if (fill.Elements().Any(element => element.LocalName == "tile")) return false;
            // Non-default destination rectangles need their own transform mapping.
            if (fill.DescendantElements(excludeUnknownContent: true).Any(rectangle => rectangle.Is(A, "fillRect") &&
                    WordXmlNodes.AnyAttribute(rectangle, static (_, _, value) => value != "0"))) return false;
            OfficeXmlNode crop = fill.Child(A, "srcRect");
            if (!TryVisibleFraction(ReadInt(crop, "l"), ReadInt(crop, "r"), out visibleWidth) ||
                !TryVisibleFraction(ReadInt(crop, "t"), ReadInt(crop, "b"), out visibleHeight)) return false;
            OfficeXmlNode drawing = picture.Ancestor(W, "drawing");
            if (drawing.IsNone || drawing.DescendantElements(excludeUnknownContent: false)
                .Any(element => element.LocalName is "sizeRelH" or "sizeRelV")) return false;
            OfficeXmlNode outerExtent = drawing.Child(Wp, "inline").Child(Wp, "extent");
            if (outerExtent.IsNone) outerExtent = drawing.Child(Wp, "anchor").Child(Wp, "extent");
            OfficeXmlNode[] groups = picture.Ancestors().Where(IsGroup).ToArray();
            OfficeXmlNode extent = groups.Length != 0
                ? picture.Child(Pic, "spPr").Child(A, "xfrm").Child(A, "ext") : outerExtent;
            if (!TryPositiveEmu(extent, "cx", out long cx) || !TryPositiveEmu(extent, "cy", out long cy)) return false;
            inchesWidth = cx / 914400D;
            inchesHeight = cy / 914400D;
            // Use the maximum axis scale for nested groups so rotation cannot under-resolve either axis.
            foreach (OfficeXmlNode group in groups) {
                OfficeXmlNode transform = ChildNamed(ChildNamed(group, "grpSpPr"), "xfrm");
                if (!TryGroupScale(transform, out double scale)) return false;
                inchesWidth *= scale;
                inchesHeight *= scale;
            }
            if (groups.Length != 0) {
                OfficeXmlNode topExtent = ChildNamed(ChildNamed(ChildNamed(groups[groups.Length - 1], "grpSpPr"), "xfrm"), "ext");
                if (!TryPositiveEmu(outerExtent, "cx", out long outerX) || !TryPositiveEmu(outerExtent, "cy", out long outerY) ||
                    !TryAttribute(topExtent, "cx", out double groupX) || !TryAttribute(topExtent, "cy", out double groupY) ||
                    groupX <= 0 || groupY <= 0) return false;
                double outerScale = Math.Max(outerX / groupX, outerY / groupY);
                inchesWidth *= outerScale;
                inchesHeight *= outerScale;
            }
        } else if (reference.Is(V, "imagedata") && reference.IsModelElement()) {
            OfficeXmlNode shape = reference.Parent;
            if (!shape.Is(V, "shape") || !HasRecognizedPlacementAncestors(shape) || shape.Ancestor(V, "group").Exists) return false;
            double? pixelsWidth = WordVmlImageGeometry.ReadDimension(shape.Attribute("style"), "width");
            double? pixelsHeight = WordVmlImageGeometry.ReadDimension(shape.Attribute("style"), "height");
            if (!pixelsWidth.HasValue || !pixelsHeight.HasValue) return false;
            if (!TryVmlCrop(reference, "cropleft", out double left) || !TryVmlCrop(reference, "cropright", out double right) ||
                !TryVmlCrop(reference, "croptop", out double top) || !TryVmlCrop(reference, "cropbottom", out double bottom)) return false;
            visibleWidth = 1 - left - right;
            visibleHeight = 1 - top - bottom;
            inchesWidth = pixelsWidth.Value / 96D;
            inchesHeight = pixelsHeight.Value / 96D;
        } else return false;
        return TryPixels(inchesWidth / visibleWidth, dpi, out width) &&
            TryPixels(inchesHeight / visibleHeight, dpi, out height);
    }

    private static bool HasRecognizedPlacementAncestors(OfficeXmlNode placement) {
        foreach (OfficeXmlNode ancestor in placement.Ancestors()) {
            if (ancestor.LocalName == "extLst" || !WordXml.IsWordStoryMarkup(ancestor)) return false;
        }
        return true;
    }

    private static bool TryPositiveEmu(OfficeXmlNode extent, string name, out long value) =>
        long.TryParse(extent.Attribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out value) && value > 0;

    private static int ReadInt(OfficeXmlNode element, string name) =>
        element.Attribute(name) is { } value ? int.Parse(value, NumberStyles.Integer, CultureInfo.InvariantCulture) : 0;

    private static OfficeXmlNode ChildNamed(OfficeXmlNode node, string name) =>
        node.Elements().FirstOrDefault(element => element.LocalName == name);

    private static bool IsGroup(OfficeXmlNode element) => element.LocalName is "wgp" or "grpSp";

    private static bool TryGroupScale(OfficeXmlNode transform, out double scale) {
        scale = 0;
        OfficeXmlNode extent = ChildNamed(transform, "ext");
        OfficeXmlNode childExtent = ChildNamed(transform, "chExt");
        if (!TryAttribute(extent, "cx", out double x) || !TryAttribute(extent, "cy", out double y) ||
            !TryAttribute(childExtent, "cx", out double childX) || !TryAttribute(childExtent, "cy", out double childY) ||
            x <= 0 || y <= 0 || childX <= 0 || childY <= 0) return false;
        scale = Math.Max(x / childX, y / childY);
        return !double.IsInfinity(scale) && !double.IsNaN(scale);
    }

    private static bool TryAttribute(OfficeXmlNode element, string name, out double value) =>
        OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(element.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out value);

    private static bool TryVisibleFraction(int first, int second, out double fraction) {
        fraction = 1D - first / 100000D - second / 100000D;
        return first >= 0 && second >= 0 && fraction > 0 && fraction <= 1;
    }

    private static bool TryVmlCrop(OfficeXmlNode image, string name, out double value) {
        string? text = image.Attribute(name);
        value = 0;
        if (string.IsNullOrEmpty(text)) return true;
        bool fixedPoint = text!.EndsWith("f", StringComparison.OrdinalIgnoreCase);
        if (fixedPoint) text = text.Substring(0, text.Length - 1);
        if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out value)) return false;
        if (fixedPoint) value /= 65536D;
        return value >= 0 && value < 1;
    }

    private static bool TryPixels(double inches, double dpi, out int pixels) {
        pixels = 0;
        double required = Math.Ceiling(inches * dpi);
        if (double.IsNaN(required) || double.IsInfinity(required) || required <= 0 || required > int.MaxValue) return false;
        pixels = (int)required;
        return true;
    }
}
