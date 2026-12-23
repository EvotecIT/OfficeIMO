using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private const double NativeTextBoxFallbackBorderPoints = 0.75D;

    /// <summary>
    /// The panel of a text box kept in the document flow. A DrawingML box keeps its own fill, outline and
    /// insets; an inline one also keeps its stored height and follows its paragraph's alignment and indents, as Word lays it out.
    /// </summary>
    private static PdfCore.PdfPanelStyle CreateNativeTextBoxPanelStyle(WordTextBox textBox, WordParagraph host,
        PdfCore.PdfParagraphStyle hostStyle, double leading) {
        var style = new PdfCore.PdfPanelStyle {
            Background = textBox.FillColor,
            BorderColor = OfficeColor.Black,
            BorderWidth = OfficeLength.Points(NativeTextBoxFallbackBorderPoints),
            Padding = CreateNativeTextBoxInsets(6D, 4D, 6D, 4D),
            SpacingAfter = OfficeLength.Points(6D),
            Alignment = MapNativeTextBoxBoxAlign(textBox.HorizontalAlignment)
        };
        double width = textBox.Width.ToPoints(), height = textBox.Height.ToPoints();
        if (!textBox.DrawingNode().IsNone && width > 0D && height > 0D)
            ApplyNativeTextBoxSourcePanel(style, textBox, width, height, host, hostStyle, leading);
        if (width > 0D) {
            style.MaxWidth = OfficeLength.Points(width);
            // A text box narrower than its padding keeps a sliver of text width.
            if (width <= style.Padding.Left.ToPoints() + style.Padding.Right.ToPoints())
                style.Padding = CreateNativeTextBoxInsets(width / 4D, style.Padding.Top.ToPoints(), width / 4D, style.Padding.Bottom.ToPoints());
        }
        return style;
    }

    private static void ApplyNativeTextBoxSourcePanel(PdfCore.PdfPanelStyle style, WordTextBox textBox, double width, double height,
        WordParagraph host, PdfCore.PdfParagraphStyle hostStyle, double leading) {
        OfficeXmlNode properties = textBox.ShapePropertiesNode();
        double corner = GetNativePlacedTextBoxCornerRadius(properties, width, height);
        OfficeShape? decoration = CreateNativeTextBoxDecoration(textBox, width, height, corner);
        style.Background = decoration?.FillColor ?? textBox.FillColor;
        style.CornerRadius = OfficeLength.Points(corner);
        double outline = GetNativePlacedTextBoxOutlineInset(decoration);
        if (decoration?.StrokeColor is { } stroke) {
            style.BorderColor = stroke;
            style.BorderWidth = OfficeLength.Points(decoration.StrokeWidth);
        } else if (!HasNativeUnmappedTextBoxOutline(properties)) {
            style.BorderColor = null;
            style.BorderWidth = OfficeLength.Zero;
        }

        OfficeXmlNode body = textBox.TextBodyPropertiesNode();
        double Inset(string name, int fallback) => Math.Max(0D, ((body.IsNone ? null : body.Int32Attr(name)) ?? fallback) / 12700D) + outline;
        double left = Inset("lIns", 91440), top = Inset("tIns", 45720), right = Inset("rIns", 91440), bottom = Inset("bIns", 45720);
        style.Padding = CreateNativeTextBoxInsets(left, top, right, bottom);

        // Anchored boxes on this route have only an approximate place in the flow, so they reserve no more than their text.
        OfficeXmlNode inline = textBox.DrawingNode().Child(WordXml.Wp, "inline");
        if (inline.IsNone) return;
        style.LeftInset = OfficeLength.Points(hostStyle.IndentStart.ToPoints() + hostStyle.FirstLineIndent.ToPoints() + GetNativeInlineEffectExtent(inline, "l"));
        style.RightInset = OfficeLength.Points(hostStyle.IndentEnd.ToPoints() + GetNativeInlineEffectExtent(inline, "r"));
        style.FitInsetsToFrame = true;
        // The box sits in its line with its effect extents, over the line's own leading. Both stay on the page of the box.
        style.SpacingBefore = OfficeLength.Points(GetNativeInlineEffectExtent(inline, "t"));
        style.ApplySpacingBeforeAtTop = true;
        style.SpacingAfter = OfficeLength.Points(GetNativeInlineEffectExtent(inline, "b") + leading);
        style.ClipSpacingAfterAtFrameEnd = true;
        style.Alignment = ResolveNativeParagraphAlign(host, allowJustify: false);
        // A box that resizes to its text takes the height of that text.
        if (!body.IsNone && body.Child(WordXml.A, "spAutoFit").Exists) return;
        style.MinimumContentHeight = Math.Max(0D, height - top - bottom);
        style.ContentAlignment = GetNativeTextBoxContentAlignment(textBox);
        style.KeepTogether = true;
        style.KeepTogetherOnlyWhenItFits = true;
    }

    /// <summary>
    /// Whether Word draws an outline that the shape mapper does not resolve: a gradient or a pattern, or the line style
    /// of the theme. It keeps the plain fallback border.
    /// </summary>
    private static bool HasNativeUnmappedTextBoxOutline(OfficeXmlNode properties) {
        if (properties.IsNone) return false;
        OfficeXmlNode outline = properties.Child(WordXml.A, "ln");
        if (outline.Child(WordXml.A, "noFill").Exists) return false;
        if (outline.Child(WordXml.A, "gradFill").Exists || outline.Child(WordXml.A, "pattFill").Exists) return true;
        OfficeXmlNode reference = properties.Parent.Child(WordXml.Wps, "style").Child(WordXml.A, "lnRef");
        return WordXml.ParseUInt32(reference.Attr("idx")) is > 0U;
    }

    private static OfficeInsets CreateNativeTextBoxInsets(double left, double top, double right, double bottom) =>
        new(OfficeLength.Points(left), OfficeLength.Points(top), OfficeLength.Points(right), OfficeLength.Points(bottom));
}
