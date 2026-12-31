using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>The node that holds a floating picture's place: its anchored drawing, or its legacy shape.</summary>
    private static OfficeXmlNode GetNativeFloatingPictureNode(WordImage image) {
        OfficeXmlNode drawing = image.DrawingNode();
        if (drawing.Exists) return drawing.Child(WordXml.Wp, "anchor") is { Exists: true } anchor && !IsNativeInlineAnchor(anchor) ? drawing : default;
        OfficeXmlNode shape = image.VmlShapeNode();
        return IsNativeFloatingVmlPicture(shape) ? shape : default;
    }

    /// <summary>
    /// The PDF files that Word writes have a floating picture of a text box, a footnote or an endnote in its line of text,
    /// whatever position and wrapping its anchor asks for.
    /// </summary>
    private static bool IsNativeInlineAnchor(OfficeXmlNode anchor) {
        OfficeXmlNode data = anchor.Child(WordXml.A, "graphic").Child(WordXml.A, "graphicData");
        return data.Elements(WordXml.Pic, "pic").Count() == 1 && GetNativeSourceDrawing(anchor.Parent).Ancestors().Any(story =>
            story.IsW("txbxContent") || story.IsW("footnote") || story.IsW("endnote"));
    }

    /// <summary>The frame of a picture that stands in a line of text, or <see cref="OfficeXmlNode.None"/> for one that floats.</summary>
    private static OfficeXmlNode GetNativeInlinePictureFrame(OfficeXmlNode drawing) {
        if (drawing.IsNone) return default;
        if (drawing.Child(WordXml.Wp, "inline") is { Exists: true } inline) return inline;
        return drawing.Child(WordXml.Wp, "anchor") is { Exists: true } anchor && IsNativeInlineAnchor(anchor) ? anchor : default;
    }

    /// <summary>A setting of a legacy picture that is drawn or changes nothing on the page: its source, its crop and its colors.</summary>
    private static bool IsNativeVmlPictureSetting(OfficeXmlAttribute attribute) => attribute.LocalName is "id" or "title" or "href" or
        "cropleft" or "croptop" or "cropright" or "cropbottom" or "gain" or "blacklevel" or "gamma" or "grayscale" or "bilevel";

    /// <summary>A legacy picture, or the picture of an embedded object, that is positioned freely instead of standing in the text.</summary>
    private static bool IsNativeFloatingVmlPicture(OfficeXmlNode shape) {
        if (shape.IsNone || !shape.Is(WordXml.V, "shape") || !(shape.Parent.IsW("pict") || shape.Parent.IsW("object")) || shape.Attr("type") != "#_x0000_t75" ||
            shape.Ancestor(WordXml.V, "group").Exists || shape.Ancestor(WordXml.Mc, "AlternateContent").Exists ||
            shape.Ancestor(WordXml.W, "txbxContent").Exists ||
            shape.Elements(WordXml.V, "imagedata").Count() != 1 ||
            !shape.Child(WordXml.V, "imagedata").Attributes().All(IsNativeVmlPictureSetting) ||
            IsNativeVmlHidden(shape)) return false;
        Dictionary<string, string> style = ParseNativeVmlStyle(shape.Attr("style"));
        return style.TryGetValue("position", out string? position) && position == "absolute" &&
            !style.ContainsKey("rotation") && !style.ContainsKey("flip");
    }

    /// <summary>A legacy rectangle or ellipse that is positioned freely instead of standing in the text.</summary>
    private static bool IsNativeFloatingVmlShape(OfficeXmlNode shape) {
        if (shape.IsNone || !IsNativeVmlBasicShape(shape) || !shape.Parent.IsW("pict") ||
            shape.Ancestor(WordXml.Mc, "AlternateContent").Exists || shape.Ancestor(WordXml.W, "txbxContent").Exists) return false;
        Dictionary<string, string> style = ParseNativeVmlStyle(shape.Attr("style"));
        return style.TryGetValue("position", out string? position) && position == "absolute" &&
            !style.ContainsKey("rotation") && !style.ContainsKey("flip");
    }

    private static bool IsNativeVmlBasicShape(OfficeXmlNode node) =>
        node.Is(WordXml.V, "rect") || node.Is(WordXml.V, "roundrect") || node.Is(WordXml.V, "oval");

    /// <summary>Reads where a floating picture or shape is placed, from its anchor or from its legacy style.</summary>
    private static bool TryReadNativeFloatingPictureLayout(OfficeXmlNode source, out WordDrawingLayoutInfo layout, WordDocument? document = null) {
        if (document != null) return TryReadNativeDrawingLayout(document, source, out layout);
        if (!source.Is(WordXml.V, "shape") && !IsNativeVmlBasicShape(source)) return WordConverterNodes.TryReadDrawingLayout(source, out layout);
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
            behindDocument: zOrder < 0L, layoutInCell: source.Attribute(WordXml.O, "allowincell") is not ("f" or "false" or "0"), allowOverlap: true, (uint)Math.Min(uint.MaxValue, relativeHeight), isGroup: false);
        return true;
    }

    private static string? ReadNativeVmlWrapType(OfficeXmlNode shape) => shape.Elements().FirstOrDefault(child =>
        child.LocalName == "wrap" && child.NamespaceUri == "urn:schemas-microsoft-com:office:word").Attr("type");
}
