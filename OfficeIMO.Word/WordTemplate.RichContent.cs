using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

public static partial class WordTemplate {
    private static OfficeXmlNode CreateHyperlink(WordPartView part, OfficeXmlNode paragraph, WordTemplateHyperlink value) {
        string relationshipId = part.AddHyperlinkRelationship(value.Uri.OriginalString, isExternal: true);
        OfficeXmlNode link = paragraph.CreateElement(W, "hyperlink");
        link.SetAttribute(R, "id", relationshipId);
        link.SetAttribute(W, "history", "true");
        if (value.Tooltip.Length > 0) link.SetAttribute(W, "tooltip", value.Tooltip);
        OfficeXmlNode run = Add(link, W, "r");
        if (value.AddStyle) {
            OfficeXmlNode properties = Add(run, W, "rPr");
            Add(properties, W, "rStyle").SetAttribute(W, "val", "Hyperlink");
            OfficeXmlNode color = Add(properties, W, "color");
            color.SetAttribute(W, "themeColor", "hyperlink");
            color.SetAttribute(W, "val", "0000FF");
            Add(properties, W, "u").SetAttribute(W, "val", "single");
        }
        SetText(Add(run, W, "t"), value.Text);
        return link;
    }

    private static OfficeXmlNode CreateImageRun(WordPartView part, WordDocument document, OfficeXmlNode paragraph, WordTemplateImage image) {
        using var stream = new MemoryStream(image.GetContentUnsafe(), writable: false);
        double? width = image.Width?.ToPixels();
        double? height = image.Height?.ToPixels();
        string? svgId = null;
        (string Id, string Name, double Width, double Height) resource;
        if (OfficeImageReader.FromExtension(image.FileName) == OfficeImageFormat.Svg &&
            WordImage.TryCreateSvgPngFallback(stream, out byte[] svg, out byte[] png, out double svgWidth, out double svgHeight)) {
            (double w, double h) = ResolveDimensions(width, height, svgWidth, svgHeight);
            using var fallback = new MemoryStream(png, writable: false);
            resource = AddImagePart(fallback, Path.ChangeExtension(image.FileName, ".png")!, w, h);
            using var original = new MemoryStream(svg, writable: false);
            svgId = AddImagePart(original, image.FileName, w, h).Id;
        } else {
            resource = AddImagePart(stream, image.FileName, width, height);
        }

        string cx = ((long)(resource.Width * 914400D / 96D)).ToString(CultureInfo.InvariantCulture);
        string cy = ((long)(resource.Height * 914400D / 96D)).ToString(CultureInfo.InvariantCulture);
        OfficeXmlNode run = paragraph.CreateElement(W, "r");
        OfficeXmlNode drawing = Add(run, W, "drawing");
        OfficeXmlNode inline = Add(drawing, Wp, "inline");
        foreach (string distance in new[] { "distT", "distB", "distL", "distR" }) inline.SetAttribute(distance, "0");
        WordXmlNodes.SetAttribute(inline, "wp14", Wp14, "editId", "50D07946");
        SetExtent(Add(inline, Wp, "extent"), cx, cy);
        OfficeXmlNode effect = Add(inline, Wp, "effectExtent");
        foreach (string edge in new[] { "l", "t", "r", "b" }) effect.SetAttribute(edge, "0");
        SetPictureIdentity(Add(inline, Wp, "docPr"), resource.Name, image.AltText);
        OfficeXmlNode locks = Add(Add(inline, Wp, "cNvGraphicFramePr"), A, "graphicFrameLocks");
        locks.SetAttribute("noChangeAspect", "1");

        OfficeXmlNode data = Add(Add(inline, A, "graphic"), A, "graphicData");
        data.SetAttribute("uri", "http://schemas.openxmlformats.org/drawingml/2006/picture");
        OfficeXmlNode picture = Add(data, Pic, "pic");
        OfficeXmlNode identity = Add(picture, Pic, "nvPicPr");
        SetPictureIdentity(Add(identity, Pic, "cNvPr"), image.FileName, image.AltText);
        Add(identity, Pic, "cNvPicPr");

        OfficeXmlNode fill = Add(picture, Pic, "blipFill");
        OfficeXmlNode blip = Add(fill, A, "blip");
        blip.SetAttribute(R, "embed", resource.Id);
        blip.SetAttribute("cstate", "print");
        OfficeXmlNode extensions = Add(blip, A, "extLst");
        OfficeXmlNode dpi = Add(extensions, A, "ext");
        dpi.SetAttribute("uri", "{28A0092B-C50C-407E-A947-70E740481C1C}");
        dpi.Append(dpi.CreateElement(A14, "useLocalDpi", "a14")).SetAttribute("val", "0");
        if (svgId != null) {
            OfficeXmlNode extension = Add(extensions, A, "ext");
            extension.SetAttribute("uri", "{96DAC541-7B7A-43D3-8B79-37D633B846F1}");
            OfficeXmlNode svgBlip = extension.CreateElement("http://schemas.microsoft.com/office/drawing/2016/SVG/main", "svgBlip", "asvg");
            svgBlip.SetAttribute(R, "embed", svgId);
            extension.Append(svgBlip);
        }
        Add(Add(fill, A, "stretch"), A, "fillRect");

        OfficeXmlNode shape = Add(picture, Pic, "spPr");
        OfficeXmlNode transform = Add(shape, A, "xfrm");
        OfficeXmlNode offset = Add(transform, A, "off");
        offset.SetAttribute("x", "0");
        offset.SetAttribute("y", "0");
        SetExtent(Add(transform, A, "ext"), cx, cy);
        OfficeXmlNode geometry = Add(shape, A, "prstGeom");
        geometry.SetAttribute("prst", "rect");
        Add(geometry, A, "avLst");
        ReassignDrawings(document, drawing);
        return run;

        (string Id, string Name, double Width, double Height) AddImagePart(Stream input, string fileName, double? w, double? h) =>
            WordImage.WithEmbeddableImage(input, fileName, (content, embeddedName, characteristics) => {
                (double actualWidth, double actualHeight) = ResolveDimensions(w, h, characteristics.Width, characteristics.Height);
                content.Position = 0;
                string id = part.AddImagePart(OfficeImageInfo.GetMimeType(characteristics.Type), content);
                return (id, Path.GetFileNameWithoutExtension(embeddedName)!, actualWidth, actualHeight);
            });
    }

    private static (double Width, double Height) ResolveDimensions(double? width, double? height, double imageWidth, double imageHeight) {
        if (width.HasValue) return (width.Value, height ?? imageHeight * width.Value / imageWidth);
        if (height.HasValue) return (imageWidth * height.Value / imageHeight, height.Value);
        return (imageWidth, imageHeight);
    }

    private static OfficeXmlNode Add(OfficeXmlNode parent, int ns, string name) => parent.Append(parent.CreateElement(ns, name));

    private static void SetExtent(OfficeXmlNode node, string cx, string cy) {
        node.SetAttribute("cx", cx);
        node.SetAttribute("cy", cy);
    }

    private static void SetPictureIdentity(OfficeXmlNode node, string name, string description) {
        node.SetAttribute("id", "0");
        node.SetAttribute("name", name);
        node.SetAttribute("descr", description);
    }

    private static void ReassignDrawings(WordDocument document, OfficeXmlNode root) {
        if (document._ownedModel is { } owned) {
            // A repeated drawing needs a new identity in each branch the SDK represented
            // as typed DrawingML. Extension lists still stay opaque.
            WordDrawingIdAllocator.ReassignOwned(owned, root, reassignTypedCompatibilityDrawings: true);
        } else if (WordPackageView.For(document).SdkDocument is { } sdk) {
            WordPackageView.ReassignDrawingIds(sdk, root);
        }
    }
}
