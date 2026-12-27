using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    /// <summary>
    /// Whether a text box can stay one in Word. Word has no notes and no other boxes inside, so the text of such a box
    /// joins the line that it is anchored to.
    /// </summary>
    private static bool KeepsTextBox(XElement frame, OdtImportContext context) => context.Story != null && CanKeepTextBox(frame);

    private static bool CanKeepTextBox(XElement frame) =>
        frame.Name == OdfNamespaces.Draw + "frame" && frame.Element(OdfNamespaces.Draw + "text-box") is { } box &&
        !frame.Ancestors(OdfNamespaces.Draw + "text-box").Any() && frame.Parent?.Name.Namespace != OdfNamespaces.Draw &&
        (ReadPoints((string?)frame.Attribute(OdfNamespaces.Svg + "width")) is > 0D || box.Attribute(OdfNamespaces.Fo + "min-width") != null) &&
        ((string?)frame.Attribute(OdfNamespaces.Text + "anchor-page-number") is null or "0" or "1") &&
        box.Descendants().All(element => element.Name.Namespace != OdfNamespaces.Draw && element.Name != OdfNamespaces.Text + "note" && !IsAnnotation(element));

    /// <summary>Adds a text box with its place, size, fill, line and formatted content.</summary>
    private static bool CopyTextBox(XElement frame, WordParagraph target, OdtImportContext context) {
        if (!KeepsTextBox(frame, context)) return false;
        XNamespace draw = OdfNamespaces.Draw, fo = OdfNamespaces.Fo, svg = OdfNamespaces.Svg;
        XElement box = frame.Element(draw + "text-box")!;
        OdtWordTarget story = context.Story!;
        // A box without a width of its own is as wide as its longest line.
        double width = ReadPoints((string?)frame.Attribute(svg + "width")) is > 0D and double stated ? stated :
            Math.Min(context.TextWidth, Math.Max(ReadPoints((string?)box.Attribute(fo + "min-width")) ?? 0D, 16D + 7D * box.Descendants()
                .Where(OdfTextTraversal.IsParagraph).Select(paragraph => new OdtParagraph(context.Document, paragraph).Text.Length).DefaultIfEmpty(0).Max()));
        double? height = ReadPoints((string?)frame.Attribute(svg + "height")), least = ReadPoints((string?)box.Attribute(fo + "min-height"));

        // The content is written after the paragraph, where links and lists find their document, and then moves into the box.
        OfficeXmlNode host = target.ParagraphNode;
        double left = Padding("left"), right = Padding("right"), top = Padding("top"), bottom = Padding("bottom");
        try {
            context.Story = null;
            CopyBlocks(box, story.ForTextBox(), context, Math.Max(36D, width - left - right));
        } finally {
            context.Story = story;
        }
        var content = new List<OfficeXmlNode>();
        for (OfficeXmlNode node = host.NextSibling; node.Exists; node = node.NextSibling)
            if (node.Is(WordXml.W, "p") || node.Is(WordXml.W, "tbl")) content.Add(node);

        WordTextBox result = target.AddTextBox(string.Empty, new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });
        OfficeXmlNode inside = result.BoxContentNode;
        if (content.Count > 0) {
            foreach (OfficeXmlNode node in inside.Children().ToList()) node.Remove();
            foreach (OfficeXmlNode node in content) {
                node.Remove();
                inside.Append(node);
            }
            // Word asks for a paragraph at the end.
            if (content[content.Count - 1].Is(WordXml.W, "tbl")) inside.Append(inside.CreateElement(WordXml.W, "p"));
        }
        ApplyFrameLayout(frame, new OdtFrameTarget(value => result.WrapText = value, value => result.HorizontalPositionRelativeFrom = value,
            value => result.VerticalPositionRelativeFrom = value, value => result.HorizontalPositionOffset = value, value => result.VerticalPositionOffset = value,
            horizontal => result.AnchorNode.Child(WordXml.Wp, horizontal ? "positionH" : "positionV")), context);

        // A box that grows with its text states the height that it has at least.
        double shown = height ?? least ?? content.Count(static node => node.Is(WordXml.W, "p")) * 14D + top + bottom;
        result.Width = OfficeLength.Points(width);
        result.Height = OfficeLength.Points(Math.Max(1D, shown));
        OfficeXmlNode shape = result.ShapePropertiesNode, extent = shape.Child(WordXml.A, "xfrm").Child(WordXml.A, "ext");
        extent.SetAttribute("cx", Emus(width));
        extent.SetAttribute("cy", Emus(Math.Max(1D, shown)));

        string? kind = Read(draw + "fill");
        bool seeThrough = Read(draw + "opacity") == "0%" || Read(OdfNamespaces.Style + "background-transparency") == "100%";
        if (kind != "none" && !seeThrough && OdfColor.TryParse(kind == "solid" ? Read(draw + "fill-color") : Read(fo + "background-color"), out OdfColor fill))
            result.FillColor = (OfficeColor)fill;
        List<OfficeBorderSide> lines = new[] { "top", "left", "bottom", "right" }
            .Select(side => OdfBorder.Parse(Read(fo + ("border-" + side), fo + "border"))).Where(static line => line is { } known && known.Width.ToPoints() > 0D)
            .Select(static line => line!.Value).ToList();
        // Word draws one single line around the whole box.
        if (lines.Count is > 0 and < 4 || lines.Distinct().Count() > 1 || lines.Count == 4 && lines[0].LineKind == OfficeBorderLineKind.Double) context.UnsupportedMeasurements++;
        if (lines.Count == 4) {
            OfficeXmlNode line = shape.CreateElement(WordXml.A, "ln");
            line.SetAttribute("w", Emus(lines[0].Width.ToPoints()));
            line.Append(line.CreateElement(WordXml.A, "solidFill")).Append(line.CreateElement(WordXml.A, "srgbClr"))
                .SetAttribute("val", OfficeColor.FromRgb(lines[0].Color.R, lines[0].Color.G, lines[0].Color.B).ToRgbHex());
            string? dash = lines[0].DashStyle switch {
                OfficeStrokeDashStyle.Dash => "dash", OfficeStrokeDashStyle.Dot => "sysDot", OfficeStrokeDashStyle.DashDot => "dashDot",
                OfficeStrokeDashStyle.DashDotDot => "lgDashDotDot", _ => null
            };
            if (dash != null) line.Append(line.CreateElement(WordXml.A, "prstDash")).SetAttribute("val", dash);
            shape.Append(line);
        }

        OfficeXmlNode body = result.BodyPropertiesNode;
        foreach ((string name, double value) in new[] { ("lIns", left), ("tIns", top), ("rIns", right), ("bIns", bottom) }) body.SetAttribute(name, Emus(value));
        string? position = Read(draw + "textarea-vertical-align");
        if (position is "middle" or "bottom") body.SetAttribute("anchor", position == "middle" ? "ctr" : "b");
        if (height != null && Read(draw + "auto-grow-height") != "true") result.AutoFit = WordTextBoxAutoFitType.NoAutoFit;

        if (OdtDocument.IsBlockDrawing(OdtDocument.SourceOf(frame)) && result.WrapText != WordTextWrapping.InLineWithText) {
            // The paragraph is only there to hold the box. A box in the line itself needs the height of that line.
            target.SpacingBefore = target.SpacingAfter = OfficeLength.Zero;
            target.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(1D));
        }
        context.TextBoxes++;
        return true;

        string? Read(params XName[] names) => context.Styles.Read(frame, OdfStyleFamily.Graphic, names);

        double Padding(string side) => Math.Max(0D, Math.Min(144D, ReadPoints(Read(fo + ("padding-" + side), fo + "padding")) ?? 0D));

        static string Emus(double points) => ((long)Math.Round(points * 12700D)).ToString(CultureInfo.InvariantCulture);
    }
}
