using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordTextBox {
    private static OfficeXmlNode CreateTextBox(WordParagraph paragraph, string text, WordImageTextWrapping wrapping) {
        OfficeXmlNode paragraphNode = paragraph.ParagraphNode;
        OfficeXmlNode root = paragraphNode.Tree == null ? OfficeXmlNode.None : paragraphNode;
        OfficeXmlNode alternate = root.CreateElement(WordXml.Mc, "AlternateContent");
        OfficeXmlNode choice = AppendBoxChild(alternate, WordXml.Mc, "Choice");
        choice.SetAttribute("Requires", "wps");
        choice.DeclareNamespace("wps", WordXml.Wps);
        OfficeXmlNode drawing = AppendBoxChild(choice, WordXml.W, "drawing");
        OfficeXmlNode inline = drawing.CreateElement(WordXml.Wp, "inline");
        foreach (string attribute in new[] { "distT", "distB", "distL", "distR" }) inline.SetAttribute(attribute, "0");
        WordXmlNodes.SetAttribute(inline, "wp14", WordXml.Wp14, "anchorId", "29D0141D");
        WordXmlNodes.SetAttribute(inline, "wp14", WordXml.Wp14, "editId", "5A52866D");
        AddBoxExtent(inline, WordXml.Wp, "extent");
        OfficeXmlNode effect = AppendBoxChild(inline, WordXml.Wp, "effectExtent");
        foreach (string name in new[] { "l", "t", "r", "b" }) effect.SetAttribute(name, "0");
        OfficeXmlNode properties = AppendBoxChild(inline, WordXml.Wp, "docPr");
        properties.SetUInt32Attribute("id", WordDrawingIdAllocator.Reserve(paragraph._document));
        properties.SetAttribute("name", "Text Box 2");
        OfficeXmlNode frame = AppendBoxChild(inline, WordXml.Wp, "cNvGraphicFramePr");
        OfficeXmlNode locks = AppendBoxChild(frame, WordXml.A, "graphicFrameLocks");
        locks.DeclareNamespace("a", locks.NamespaceUri);
        WriteBoxGraphic(inline, text);
        drawing.Append(wrapping == WordImageTextWrapping.InLineWithText ? inline : WordWrapTextImage.ConvertToAnchor(inline, wrapping));
        return paragraph.AppendInlineDrawing(alternate);
    }

    private static void WriteBoxGraphic(OfficeXmlNode frame, string text) {
        OfficeXmlNode graphic = AppendBoxChild(frame, WordXml.A, "graphic");
        graphic.DeclareNamespace("a", graphic.NamespaceUri);
        OfficeXmlNode data = AppendBoxChild(graphic, WordXml.A, "graphicData");
        data.SetAttribute("uri", WordXml.Wps);
        OfficeXmlNode shape = AppendBoxShapeChild(data, "wsp");
        shape.DeclareNamespace("wps", WordXml.Wps);
        OfficeXmlNode nonVisual = AppendBoxShapeChild(shape, "cNvSpPr");
        nonVisual.SetAttribute("txBox", "1");
        AppendBoxChild(nonVisual, WordXml.A, "spLocks").SetAttribute("noChangeArrowheads", "1");

        OfficeXmlNode properties = AppendBoxShapeChild(shape, "spPr");
        properties.SetAttribute("bwMode", "auto");
        OfficeXmlNode transform = AppendBoxChild(properties, WordXml.A, "xfrm");
        OfficeXmlNode offset = AppendBoxChild(transform, WordXml.A, "off");
        offset.SetAttribute("x", "0");
        offset.SetAttribute("y", "0");
        AddBoxExtent(transform, WordXml.A, "ext");
        OfficeXmlNode geometry = AppendBoxChild(properties, WordXml.A, "prstGeom");
        geometry.SetAttribute("prst", "rect");
        AppendBoxChild(geometry, WordXml.A, "avLst");

        OfficeXmlNode textbox = AppendBoxShapeChild(shape, "txbx");
        WriteBoxText(AppendBoxChild(textbox, WordXml.W, "txbxContent"), text);
        OfficeXmlNode body = AppendBoxShapeChild(shape, "bodyPr");
        foreach ((string name, string value) in DefaultBoxBodyAttributes) body.SetAttribute(name, value);
        AppendBoxChild(body, WordXml.A, "spAutoFit");
    }

    private static readonly (string Name, string Value)[] DefaultBoxBodyAttributes = {
        ("rot", "0"), ("vert", "horz"), ("wrap", "square"), ("lIns", "91440"), ("tIns", "45720"),
        ("rIns", "91440"), ("bIns", "45720"), ("anchor", "t"), ("anchorCtr", "0")
    };

    private static void WriteBoxText(OfficeXmlNode content, string text) {
        OfficeXmlNode paragraph = AppendBoxChild(content, WordXml.W, "p");
        paragraph.SetAttribute(WordXml.W, "rsidR", "00000000");
        paragraph.SetAttribute(WordXml.W, "rsidRDefault", "006713BC");
        WordXmlNodes.SetAttribute(paragraph, "w14", WordXml.W14, "paraId", "100FFE99");
        WordXmlNodes.SetAttribute(paragraph, "w14", WordXml.W14, "textId", "27C5287F");
        OfficeXmlNode properties = AppendBoxChild(paragraph, WordXml.W, "pPr");
        AppendBoxChild(properties, WordXml.W, "spacing").SetAttribute(WordXml.W, "after", "0");
        AppendBoxChild(properties, WordXml.W, "rPr");
        OfficeXmlNode run = AppendBoxChild(paragraph, WordXml.W, "r");
        AppendBoxChild(run, WordXml.W, "rPr");
        foreach (string line in text.Split(new[] { Environment.NewLine, "\r\n", "\n", "\r" }, StringSplitOptions.None)) {
            AppendBoxChild(run, WordXml.W, "t").SetInnerText(line);
            AppendBoxChild(run, WordXml.W, "br");
        }
    }

    private static void AddBoxExtent(OfficeXmlNode parent, int ns, string name) {
        OfficeXmlNode extent = AppendBoxChild(parent, ns, name);
        extent.SetAttribute("cx", "2360930");
        extent.SetAttribute("cy", "1404620");
    }

    private static OfficeXmlNode AppendBoxChild(OfficeXmlNode parent, int ns, string name) =>
        WordParagraph.InsertBeforeTerminalExtension(parent, parent.CreateElement(ns, name));
    private static OfficeXmlNode AppendBoxShapeChild(OfficeXmlNode parent, string name) =>
        WordParagraph.InsertBeforeTerminalExtension(parent, parent.CreateElement(WordXml.Wps, name, "wps"));
}
