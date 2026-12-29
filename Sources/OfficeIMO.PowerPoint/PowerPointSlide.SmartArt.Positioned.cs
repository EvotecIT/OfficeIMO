using OfficeIMO.Drawing;
using System.Text;
using System.Xml.Linq;
using static OfficeIMO.Drawing.OfficeDiagramLayoutDefinitions;

namespace OfficeIMO.PowerPoint;

public partial class PowerPointSlide {
    internal static bool HasPositionedNodes(PowerPointSmartArtType type) =>
        type is PowerPointSmartArtType.ChevronProcess or PowerPointSmartArtType.VerticalProcess or PowerPointSmartArtType.HorizontalList;

    private static (string Shape, double X, double Y, double Width, double Height) NodeFrame(
        PowerPointSmartArtType type, int index, int count) =>
        OfficeDiagramDrawingRenderer.NodeFrame(PositionedKind(type), index, count);

    private static OfficeDiagramKind PositionedKind(PowerPointSmartArtType type) => type switch {
        PowerPointSmartArtType.VerticalProcess => OfficeDiagramKind.VerticalProcess,
        PowerPointSmartArtType.ChevronProcess => OfficeDiagramKind.ChevronProcess,
        _ => OfficeDiagramKind.HorizontalList
    };

    private static XElement PositionedLayout(PowerPointSmartArtType type, int count) {
        XElement root = CreateSmartArtCanvas(type.ToString(), CreateAlgorithm("composite"));
        XElement constraints = DiagramElement("constrLst");
        root.Add(constraints, DiagramElement("ruleLst"));
        for (int i = 0; i < count; i++) {
            var frame = NodeFrame(type, i, count);
            string name = "item" + (i + 1);
            // The positioned layouts use the same axes as the persisted DrawingML frame.
            constraints.Add(CreateNamedConstraint("w", name, "w", frame.Width),
                CreateNamedConstraint("h", name, "h", frame.Height),
                CreateNamedConstraint("ctrX", name, "w", frame.X),
                CreateNamedConstraint("ctrY", name, "h", frame.Y));
            XElement node = CreateIndexedTextLayoutNode(name, frame.Shape, (uint)i + 1);
            double? adjustment = type switch {
                PowerPointSmartArtType.ChevronProcess => OfficeDiagramDrawingRenderer.ChevronTip,
                PowerPointSmartArtType.VerticalProcess => OfficeDiagramDrawingRenderer.VerticalArrowShaft,
                _ => null
            };
            if (adjustment.HasValue) {
                node.Element(SmartArtDiagram + "shape")!.Element(SmartArtDiagram + "adjLst")!.Add(
                    DiagramElement("adj", new XAttribute("idx", 1), new XAttribute("val", adjustment.Value)));
            }
            root.Add(node);
        }
        constraints.Add(CreateConstraint("primFontSz", ("for", "ch"), ("ptType", "node"), ("op", "equ"), ("val", OfficeDiagramDrawingRenderer.PositionedFontSize)));
        return root;
    }

    internal static XElement PositionedTransform(PowerPointSmartArtType type, int index, int count, long width, long height) {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var frame = NodeFrame(type, index, count);
        return new XElement(a + "xfrm",
            new XElement(a + "off", new XAttribute("x", (long)((frame.X - frame.Width / 2) * width)),
                new XAttribute("y", (long)((frame.Y - frame.Height / 2) * height))),
            new XElement(a + "ext", new XAttribute("cx", Math.Max(1L, (long)(frame.Width * width))),
                new XAttribute("cy", Math.Max(1L, (long)(frame.Height * height)))));
    }

    internal static byte[] CreatePositionedDrawing(PowerPointSmartArtType type, ref byte[] model, string id, long width, long height, string fontFamily) {
        XNamespace dsp = "http://schemas.microsoft.com/office/drawing/2008/diagram";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement data = XElement.Parse(Encoding.UTF8.GetString(model));
        data.Add(DiagramElement("extLst", new XElement(a + "ext", new XAttribute("uri", dsp.NamespaceName),
            new XElement(dsp + "dataModelExt", new XAttribute(XNamespace.Xmlns + "dsp", dsp.NamespaceName),
                new XAttribute("relId", id), new XAttribute("minVer", SmartArtDiagram.NamespaceName)))));
        model = Encoding.UTF8.GetBytes(data.ToString(SaveOptions.DisableFormatting));
        var tree = new XElement(dsp + "spTree",
            new XElement(dsp + "nvGrpSpPr", NonVisual(0), new XElement(dsp + "cNvGrpSpPr")),
            new XElement(dsp + "grpSpPr"));
        var points = data.Descendants(SmartArtDiagram + "pt").Where(p => (string?)p.Attribute("type") != "doc").ToArray();
        // Preset geometry stores the same adjustment in 100,000ths, and a list with one of them has the others too.
        XElement Guide(string name, double share) => new(a + "gd", new XAttribute("name", name), new XAttribute("fmla", "val " + (int)(share * 100000D)));
        XElement[] tip = type switch {
            PowerPointSmartArtType.ChevronProcess => new[] { Guide("adj", OfficeDiagramDrawingRenderer.ChevronTip) },
            PowerPointSmartArtType.VerticalProcess => new[] { Guide("adj1", OfficeDiagramDrawingRenderer.VerticalArrowShaft), Guide("adj2", 0.5D) },
            _ => Array.Empty<XElement>()
        };
        for (int i = 0; i < points.Length; i++) {
            var frame = NodeFrame(type, i, points.Length);
            var transform = PositionedTransform(type, i, points.Length, width, height);
            var properties = new XElement(dsp + "spPr", transform,
                new XElement(a + "prstGeom", new XAttribute("prst", frame.Shape), new XElement(a + "avLst", tip)),
                // The accent1_2 colour scheme the diagram declares fills every node with the theme's first accent and writes
                // its text in the light theme colour, which is what PowerPoint draws when it lays the diagram out again.
                SchemeFill("accent1"), new XElement(a + "ln", new XElement(a + "noFill")));
            var text = new XElement(dsp + "txBody",
                new XElement(a + "bodyPr", new XAttribute("anchor", "ctr"), new XElement(a + "normAutofit")),
                new XElement(a + "lstStyle"),
                new XElement(a + "p", new XElement(a + "pPr", new XAttribute("algn", "ctr"),
                        new XElement(a + "lnSpc", new XElement(a + "spcPct", new XAttribute("val", 90000)))),
                    new XElement(a + "r", new XElement(a + "rPr", SchemeFill("lt1")),
                        new XElement(a + "t", points[i].Element(SmartArtDiagram + "t")!.Value))));
            tree.Add(new XElement(dsp + "sp", new XAttribute(points[i].Attribute("modelId")!),
                new XElement(dsp + "nvSpPr", NonVisual(i + 1), new XElement(dsp + "cNvSpPr")), properties, text));
        }
        SetPositionedTextSize(type, tree, fontFamily, width, height);
        var drawing = new XElement(dsp + "drawing", new XAttribute(XNamespace.Xmlns + "dsp", dsp.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "a", a.NamespaceName), tree);
        return Encoding.UTF8.GetBytes(drawing.ToString(SaveOptions.DisableFormatting));

        XElement NonVisual(int index) => new(dsp + "cNvPr", new XAttribute("id", index), new XAttribute("name", "Node " + index));
        XElement SchemeFill(string color) => new(a + "solidFill", new XElement(a + "schemeClr", new XAttribute("val", color)));
    }

    /// <summary>Gives all labels of a stored drawing the size at which PowerPoint fits them, with the margins that belong to it.</summary>
    internal static void SetPositionedTextSize(PowerPointSmartArtType type, XElement tree, string fontFamily, long width, long height) {
        XNamespace dsp = "http://schemas.microsoft.com/office/drawing/2008/diagram";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement[] bodies = tree.Elements(dsp + "sp").Select(shape => shape.Element(dsp + "txBody")).OfType<XElement>().ToArray();
        if (bodies.Length == 0 || width <= 0L || height <= 0L) return;
        double size = OfficeDiagramDrawingRenderer.PositionedTextSize(PositionedKind(type),
            bodies.Select(body => PowerPointSmartArt.ReadNodeText(body, a)).ToArray(),
            fontFamily, OfficeLength.Emus(width).ToPoints(), OfficeLength.Emus(height).ToPoints());
        long margin = OfficeLength.Points(size * OfficeDiagramDrawingRenderer.TextMargin).ToEmus();
        foreach (XElement body in bodies) {
            foreach (string side in new[] { "lIns", "tIns", "rIns", "bIns" }) body.Element(a + "bodyPr")?.SetAttributeValue(side, margin);
            foreach (XElement properties in body.Descendants().Where(element => element.Name == a + "rPr" || element.Name == a + "endParaRPr")) {
                properties.SetAttributeValue("sz", (int)(size * 100D));
            }
        }
    }
}
