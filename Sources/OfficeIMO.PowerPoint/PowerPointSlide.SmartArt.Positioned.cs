using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.PowerPoint;

public partial class PowerPointSlide {
    internal static bool HasPositionedNodes(PowerPointSmartArtType type) =>
        type is PowerPointSmartArtType.ChevronProcess or PowerPointSmartArtType.VerticalProcess or PowerPointSmartArtType.HorizontalList;

    // Fractions of the diagram frame drive both the native constraints and the persisted drawing.
    private static (string Shape, double X, double Y, double Width, double Height) NodeFrame(
        PowerPointSmartArtType type, int index, int count) {
        double center = (index + 0.5D) / count;
        return type switch {
            PowerPointSmartArtType.VerticalProcess => ("downArrow", 0.5D, center, 0.64D, 0.94D / count),
            PowerPointSmartArtType.ChevronProcess => ("chevron", center, 0.5D, 0.98D / count, 0.42D),
            _ => ("roundRect", center, 0.5D, 0.9D / count, 0.58D)
        };
    }

    private static XElement PositionedLayout(PowerPointSmartArtType type, int count) {
        XElement root = CreateSmartArtCanvas(type.ToString(), CreateAlgorithm("composite"));
        XElement constraints = DiagramElement("constrLst");
        root.Add(constraints, DiagramElement("ruleLst"));
        for (int i = 0; i < count; i++) {
            var frame = NodeFrame(type, i, count);
            string name = "item" + (i + 1);
            AppendPositionConstraints(constraints, name, frame.Width, frame.Height, frame.X, frame.Y);
            root.Add(CreateIndexedTextLayoutNode(name, frame.Shape, (uint)i + 1, square: false));
        }
        return root;
    }

    internal static byte[] CreatePositionedDrawing(PowerPointSmartArtType type, ref byte[] model, string id, long width, long height) {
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
        for (int i = 0; i < points.Length; i++) {
            var frame = NodeFrame(type, i, points.Length);
            var transform = new XElement(a + "xfrm",
                new XElement(a + "off", new XAttribute("x", (long)((frame.X - frame.Width / 2) * width)),
                    new XAttribute("y", (long)((frame.Y - frame.Height / 2) * height))),
                new XElement(a + "ext", new XAttribute("cx", Math.Max(1L, (long)(frame.Width * width))),
                    new XAttribute("cy", Math.Max(1L, (long)(frame.Height * height)))));
            var properties = new XElement(dsp + "spPr", transform,
                new XElement(a + "prstGeom", new XAttribute("prst", frame.Shape), new XElement(a + "avLst")),
                Fill(i % 2 == 0 ? "245594" : "126D78"), new XElement(a + "ln", new XElement(a + "noFill")));
            var text = new XElement(dsp + "txBody",
                new XElement(a + "bodyPr", new XAttribute("anchor", "ctr"), new XElement(a + "normAutofit")),
                new XElement(a + "lstStyle"),
                new XElement(a + "p", new XElement(a + "pPr", new XAttribute("algn", "ctr")),
                    new XElement(a + "r", new XElement(a + "rPr", new XAttribute("sz", 1600), Fill("FFFFFF")),
                        new XElement(a + "t", points[i].Element(SmartArtDiagram + "t")!.Value))));
            tree.Add(new XElement(dsp + "sp", new XAttribute(points[i].Attribute("modelId")!),
                new XElement(dsp + "nvSpPr", NonVisual(i + 1), new XElement(dsp + "cNvSpPr")), properties, text));
        }
        var drawing = new XElement(dsp + "drawing", new XAttribute(XNamespace.Xmlns + "dsp", dsp.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "a", a.NamespaceName), tree);
        return Encoding.UTF8.GetBytes(drawing.ToString(SaveOptions.DisableFormatting));

        XElement NonVisual(int index) => new(dsp + "cNvPr", new XAttribute("id", index), new XAttribute("name", "Node " + index));
        XElement Fill(string rgb) => new(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", rgb)));
    }
}
