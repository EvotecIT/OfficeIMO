using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>The node that holds a floating picture's place: its anchored drawing, or its legacy shape.</summary>
    private static OfficeXmlNode GetNativeFloatingPictureNode(WordImage image) {
        OfficeXmlNode drawing = image.DrawingNode();
        if (drawing.Exists) return drawing.Child(WordXml.Wp, "anchor").Exists ? drawing : default;
        OfficeXmlNode shape = image.VmlShapeNode();
        return IsNativeFloatingVmlPicture(shape) ? shape : default;
    }

    /// <summary>A legacy picture without effects that is positioned freely instead of standing in the text.</summary>
    private static bool IsNativeFloatingVmlPicture(OfficeXmlNode shape) {
        if (shape.IsNone || !shape.Is(WordXml.V, "shape") || !shape.Parent.IsW("pict") || shape.Attr("type") != "#_x0000_t75" ||
            shape.Ancestor(WordXml.V, "group").Exists || shape.Ancestor(WordXml.Mc, "AlternateContent").Exists ||
            shape.Ancestor(WordXml.W, "tc").Exists || shape.Ancestor(WordXml.W, "txbxContent").Exists ||
            shape.Elements(WordXml.V, "imagedata").Count() != 1 ||
            shape.Child(WordXml.V, "imagedata").Attributes().Any(attribute => attribute.LocalName is not ("id" or "title")) ||
            IsNativeVmlHidden(shape)) return false;
        Dictionary<string, string> style = ParseNativeVmlStyle(shape.Attr("style"));
        return style.TryGetValue("position", out string? position) && position == "absolute" &&
            !style.ContainsKey("rotation") && !style.ContainsKey("flip");
    }

    /// <summary>True for the image of a legacy picture that stands in the text or floats in a way that is drawn.</summary>
    private static bool IsNativeDrawnVmlPicture(OfficeXmlNode image) => image.Is(WordXml.V, "imagedata") && !IsNativeVmlHidden(image.Parent) &&
        (!ParseNativeVmlStyle(image.Parent.Attr("style")).TryGetValue("position", out string? position) || position != "absolute" || IsNativeFloatingVmlPicture(image.Parent));

    /// <summary>Reads where a floating picture is placed, from its anchor or from its legacy style.</summary>
    private static bool TryReadNativeFloatingPictureLayout(OfficeXmlNode source, out WordDrawingLayoutInfo layout, WordDocument? document = null) {
        if (!source.Is(WordXml.V, "shape"))
            return document == null ? WordConverterNodes.TryReadDrawingLayout(source, out layout) : TryReadNativeDrawingLayout(document, source, out layout);
        layout = null!;
        Dictionary<string, string> style = ParseNativeVmlStyle(source.Attr("style"));
        string? Value(string name) => style.TryGetValue(name, out string? value) ? value.ToLowerInvariant() : null;
        // Without a reference a position is measured from the column and the paragraph that anchors the picture.
        string? horizontal = (Value("mso-position-horizontal-relative") ?? "text") switch {
            "text" => "column", "margin" => "margin", "page" => "page", _ => null
        };
        string? vertical = (Value("mso-position-vertical-relative") ?? "text") switch {
            "text" => "paragraph", "line" => "line", "margin" => "margin", "page" => "page", _ => null
        };
        if (horizontal == null || vertical == null ||
            ResolveNativeVmlLength(Value("width"), 0D, 0D) is not double width || !(width > 0D) ||
            ResolveNativeVmlLength(Value("height"), 0D, 0D) is not double height || !(height > 0D)) return false;
        string? Alignment(string name) => Value(name) is { } value && value != "absolute" ? value : null;
        OfficeLength Offset(string margin, string edge) => OfficeLength.Points(
            (ResolveNativeVmlLength(Value(margin), 0D, 0D) ?? 0D) + (ResolveNativeVmlLength(Value(edge), 0D, 0D) ?? 0D));
        string? horizontalAlignment = Alignment("mso-position-horizontal");
        // A paragraph has no height to align in, so only its offset counts.
        string? verticalAlignment = vertical is "paragraph" or "line" ? null : Alignment("mso-position-vertical");
        long zOrder = long.TryParse(Value("z-index"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long parsed) ? parsed : 0L;
        // Word writes the order of a picture behind the text as the same number counted down from twice its first level.
        const long BehindTextOrigin = 2L * 251658240L;
        long relativeHeight = zOrder < 0L ? Math.Max(0L, BehindTextOrigin + zOrder) : zOrder;
        layout = new WordDrawingLayoutInfo(WordDrawingPlacementKind.Anchored, string.Empty, OfficeLength.Points(width), OfficeLength.Points(height),
            horizontal, vertical,
            horizontalAlignment == null ? Offset("margin-left", "left") : null, verticalAlignment == null ? Offset("margin-top", "top") : null,
            horizontalAlignment, verticalAlignment, usesSimplePosition: false,
            ReadNativeVmlWrapType(source) switch {
                null or "none" => WordDrawingWrapKind.None,
                "topAndBottom" => WordDrawingWrapKind.TopAndBottom,
                _ => WordDrawingWrapKind.Square
            },
            behindDocument: zOrder < 0L, layoutInCell: true, allowOverlap: true, (uint)Math.Min(uint.MaxValue, relativeHeight), isGroup: false);
        return true;
    }

    private static string? ReadNativeVmlWrapType(OfficeXmlNode shape) => shape.Elements().FirstOrDefault(child =>
        child.LocalName == "wrap" && child.NamespaceUri == "urn:schemas-microsoft-com:office:word").Attr("type");
}
