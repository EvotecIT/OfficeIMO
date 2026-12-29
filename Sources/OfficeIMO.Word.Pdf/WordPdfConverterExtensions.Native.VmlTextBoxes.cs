using System.Globalization;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>The <c>v:textbox</c> that holds a legacy box's text, or none for a DrawingML box.</summary>
    private static OfficeXmlNode GetNativeVmlTextBoxNode(WordTextBox box) =>
        box.DrawingNode().Exists ? default : box.ContentNode().Ancestor(WordXml.V, "textbox");

    /// <summary>Resolves an absolutely positioned legacy text box to its page rectangle.</summary>
    private static bool TryGetNativeVmlTextBoxFrame(WordTextBox box, WordSection section, WordPdfExportOptions? options,
        global::OfficeIMO.OfficePageSize page, out NativePlacedTextBoxFrame? frame) {
        frame = null;
        OfficeXmlNode textBox = GetNativeVmlTextBoxNode(box);
        OfficeXmlNode shape = textBox.Parent;
        if (textBox.IsNone || shape.IsNone || shape.Ancestor(WordXml.V, "group").Exists ||
            shape.Ancestors().Any(parent => parent.IsW("hdr") || parent.IsW("ftr"))) return false;
        Dictionary<string, string> style = ParseNativeVmlStyle(shape.Attr("style"));
        string? Value(string name) => style.TryGetValue(name, out string? value) ? value.ToLowerInvariant() : null;
        if (Value("position") != "absolute" || IsNativeVmlHidden(shape) ||
            ParseNativeVmlStyle(textBox.Attr("style")).TryGetValue("layout-flow", out string? flow) && flow != "horizontal") return false;
        global::OfficeIMO.OfficeInsets margins = GetNativeMargins(section, options, (0D, 0D));
        double pageWidth = page.Width.ToPoints(), pageHeight = page.Height.ToPoints();
        double marginLeft = margins.Left.ToPoints(), marginRight = margins.Right.ToPoints();
        double marginTop = margins.Top.ToPoints(), marginBottom = margins.Bottom.ToPoints();
        double width = ResolveNativeVmlPercent(style, "mso-width-percent",
                Value("mso-width-relative") == "page" ? pageWidth : pageWidth - marginLeft - marginRight) ??
            ResolveNativeVmlLength(Value("width"), 0D, 0D) ?? 0D;
        double height = ResolveNativeVmlPercent(style, "mso-height-percent",
                Value("mso-height-relative") == "page" ? pageHeight : pageHeight - marginTop - marginBottom) ??
            ResolveNativeVmlLength(Value("height"), 0D, 0D) ?? 0D;
        if (!(width > 0D) || !(height > 0D)) return false;

        // Without a reference a position is measured from the column and the paragraph that anchors the box.
        string horizontal = Value("mso-position-horizontal-relative") ?? "text";
        string vertical = Value("mso-position-vertical-relative") ?? "text";
        if (horizontal is not ("text" or "margin" or "page") || vertical is not ("text" or "margin" or "page" or "line")) return false;
        if (vertical == "line" && HasNativeLineContentBefore(box.Document, shape)) return false;
        if (horizontal == "text" && section.Node().WChild("cols") is { IsNone: false } columns &&
            (WordXml.ParseInt16(columns.WAttr("num")) > 1 || columns.Elements().Count() > 1)) return false;
        string? horizontalAlignment = Value("mso-position-horizontal"), verticalAlignment = Value("mso-position-vertical");
        if (horizontalAlignment == "absolute") horizontalAlignment = null;
        if (verticalAlignment == "absolute") verticalAlignment = null;
        double Offset(string margin, string edge) => (ResolveNativeVmlLength(Value(margin), 0D, 0D) ?? 0D) + (ResolveNativeVmlLength(Value(edge), 0D, 0D) ?? 0D);
        bool paragraphRelative = vertical is "text" or "line";
        if (!TryGetNativeGroupAxis(horizontal == "text" ? "margin" : horizontal, horizontalAlignment == null ? Offset("margin-left", "left") : null,
                horizontalAlignment, pageWidth, marginLeft, marginRight, width, false, out double x) ||
            !TryGetNativeGroupAxis(paragraphRelative ? "paragraph" : vertical, verticalAlignment == null || paragraphRelative ? Offset("margin-top", "top") : null,
                verticalAlignment, pageHeight, marginTop, marginBottom, height, true, out double y)) return false;
        if (!TryReadNativeVmlTextBoxExclusion(shape, style, out PdfCore.PdfImageTextExclusion? exclusion)) return false;

        (double left, double top, double right, double bottom) = GetNativeVmlTextBoxInsets(textBox, width, height, out double corner);
        long zOrder = long.TryParse(Value("z-index"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long z) ? z : 0L;
        var placed = new NativePlacedTextBoxFrame(x, y, width, height, left, top, right, bottom,
            ParagraphRelative: paragraphRelative, MarginOrigin: horizontal == "page" ? null : marginLeft,
            BehindDocument: zOrder < 0L && exclusion == null, ZOrder: zOrder, Exclusion: exclusion, CornerRadius: corner,
            Rotation: GetNativeVmlRotationDegrees(shape) ?? 0D, FirstLineRelative: vertical == "line",
            VerticalAlignment: paragraphRelative ? null : verticalAlignment,
            VerticalMargins: paragraphRelative ? null : CreateNativeVerticalMarginAnchor(vertical, verticalAlignment, margins));
        double outline = GetNativePlacedTextBoxOutlineInset(CreateNativeVmlTextBoxDecoration(box, placed));
        if (!CanLayOutNativePlacedTextBoxContent(box.ContentNode(), GetNativeTextBoxParagraphs(box), width - placed.LeftInset - placed.RightInset - 2D * outline)) return false;
        frame = placed;
        return true;
    }

    /// <summary>The insets of a legacy box's text at a size, inside its round corners or its ellipse.</summary>
    private static (double Left, double Top, double Right, double Bottom) GetNativeVmlTextBoxInsets(OfficeXmlNode textBox, double width, double height, out double corner) {
        OfficeXmlNode shape = textBox.Parent;
        double[] insets = { 7.2D, 3.6D, 7.2D, 3.6D };
        string[] parts = (textBox.Attr("inset") ?? string.Empty).Split(',');
        for (int index = 0; index < Math.Min(parts.Length, insets.Length); index++)
            if (ResolveNativeVmlLength(parts[index], 0D, 0D) is { } inset && inset >= 0D) insets[index] = inset;
        corner = shape.LocalName == "roundrect" ? GetNativeVmlRoundRectCornerRadius(shape, width, height) : 0D;
        double insetX = shape.LocalName == "oval" ? width * 0.146447D : corner * 0.29289D;
        double insetY = shape.LocalName == "oval" ? height * 0.146447D : corner * 0.29289D;
        return (insets[0] + insetX, insets[1] + insetY, insets[2] + insetX, insets[3] + insetY);
    }

    /// <summary>Reads a legacy shape's <c>w10:wrap</c>. Without one the shape leaves the text alone.</summary>
    private static bool TryReadNativeVmlTextBoxExclusion(OfficeXmlNode shape, Dictionary<string, string> style,
        out PdfCore.PdfImageTextExclusion? exclusion) {
        exclusion = null;
        OfficeXmlNode wrap = shape.Elements().FirstOrDefault(child => child.LocalName == "wrap" &&
            child.NamespaceUri == "urn:schemas-microsoft-com:office:word");
        string? type = wrap.Attr("type");
        if (type is null or "none") return true;
        PdfCore.PdfImageTextWrapKind kind = type == "topAndBottom" ? PdfCore.PdfImageTextWrapKind.TopAndBottom : PdfCore.PdfImageTextWrapKind.Square;
        PdfCore.PdfImageTextWrapSide side = wrap.Attr("side") switch {
            "left" => PdfCore.PdfImageTextWrapSide.Left,
            "right" => PdfCore.PdfImageTextWrapSide.Right,
            "largest" => PdfCore.PdfImageTextWrapSide.Largest,
            _ => PdfCore.PdfImageTextWrapSide.BothSides
        };
        double Distance(string name, double fallback) => Math.Max(0D, ResolveNativeVmlLength(
            style.TryGetValue("mso-wrap-distance-" + name, out string? value) ? value : null, 0D, 0D) ?? fallback);
        exclusion = new PdfCore.PdfImageTextExclusion(kind, side,
            Distance("left", 9D), Distance("top", 0D), Distance("right", 9D), Distance("bottom", 0D));
        return true;
    }

    /// <summary>The legacy box's own fill and outline, painted under its text.</summary>
    private static OfficeShape? CreateNativeVmlTextBoxDecoration(WordTextBox box, NativePlacedTextBoxFrame frame) {
        OfficeXmlNode element = GetNativeVmlTextBoxNode(box).Parent;
        if (element.IsNone) return null;
        OfficeShape shape = element.LocalName switch {
            "oval" => OfficeShape.Ellipse(frame.Width, frame.Height),
            "roundrect" => OfficeShape.RoundedRectangle(frame.Width, frame.Height, frame.CornerRadius),
            _ => OfficeShape.Rectangle(frame.Width, frame.Height)
        };
        ApplyNativeVmlShapeStyle(shape, element);
        return shape.FillColor != null || shape.FillGradient != null || shape.StrokeColor != null && shape.StrokeWidth > 0D ? shape : null;
    }
}
