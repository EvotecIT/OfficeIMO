using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>Admits a rectangular inline VML picture without extending support to floating shapes or picture effects.</summary>
    private static bool IsNativeInlineVmlPicture(OfficeXmlNode shape) {
        if (shape.IsNone || !shape.Is(V, "shape") || !(shape.Parent.IsW("pict") || shape.Parent.IsW("object")) ||
            shape.Attr("type") != "#_x0000_t75" || shape.Ancestor(V, "group").Exists ||
            shape.Elements().Any(child => !child.Is(V, "imagedata") && child.LocalName != "lock" &&
                !(child.LocalName == "wrap" && child.Attr("type") == "inline")) ||
            shape.Elements(V, "imagedata").Count() != 1 ||
            WordVmlImageGeometry.ReadDimension(shape.Attr("style"), "width") is not double width || width <= 0D ||
            WordVmlImageGeometry.ReadDimension(shape.Attr("style"), "height") is not double height || height <= 0D)
            return false;

        // Current image style mapping has no VML crop/effect or floating-frame
        // projection. Such sources retain their established bounded fallback.
        // The picture shape type is unfilled, so a fill colour alone paints nothing. Neither do border colours without
        // a border, and the address of a linked picture says only where the stored one came from.
        if (shape.Attributes().Any(attribute => attribute.LocalName is not ("id" or "spid" or "type" or "style" or "alt" or "ole" or "fillcolor" or
                "bordertopcolor" or "borderleftcolor" or "borderbottomcolor" or "borderrightcolor") &&
                !(attribute.LocalName == "stroked" && attribute.Value is "f" or "false")) ||
            shape.Child(V, "imagedata").Attributes().Any(attribute => attribute.LocalName is not ("id" or "title" or "href"))) return false;
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string declaration in (shape.Attr("style") ?? string.Empty).Split(';')) {
            if (string.IsNullOrWhiteSpace(declaration)) continue;
            int colon = declaration.IndexOf(':');
            string name = colon < 0 ? declaration : declaration.Substring(0, colon).Trim().ToLowerInvariant();
            string value = colon < 0 ? string.Empty : declaration.Substring(colon + 1).Trim().ToLowerInvariant();
            bool plain = name switch {
                "width" or "height" => names.Add(name),
                "visibility" => value == "visible",
                "mso-wrap-style" => value == "square",
                "mso-width-percent" or "mso-height-percent" => value == "0",
                // These describe a floating frame, and a picture without an absolute position has none.
                "margin-left" or "margin-top" => value.TrimEnd('p', 't') == "0",
                "mso-position-horizontal" or "mso-position-vertical" or "mso-position-horizontal-relative" or
                    "mso-position-vertical-relative" or "z-index" => true,
                _ => false
            };
            if (!plain) return false;
        }
        return true;
    }

    /// <summary>Keeps the running-story admission and paragraph image projection on the same VML profile.</summary>
    private static bool IsNativeRunningVmlPicture(OfficeXmlNode picture) {
        OfficeXmlNode[] shapes = picture.Elements(V, "shape").ToArray();
        return shapes.Length == 1 && IsNativeInlineVmlPicture(shapes[0]) &&
            picture.Elements().All(child => child.Is(V, "shapetype") || child == shapes[0] ||
                // An embedded object is drawn as its stored picture.
                picture.IsW("object") && child.LocalName == "OLEObject");
    }
}
