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

    /// <summary>A stored drawing without shapes, which the layout fills once the diagram is on its slide. The data of the diagram names it.</summary>
    internal static byte[] CreatePositionedDrawing(ref byte[] model, string id) {
        XNamespace dsp = "http://schemas.microsoft.com/office/drawing/2008/diagram";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement data = XElement.Parse(Encoding.UTF8.GetString(model));
        data.Add(DiagramElement("extLst", new XElement(a + "ext", new XAttribute("uri", dsp.NamespaceName),
            new XElement(dsp + "dataModelExt", new XAttribute(XNamespace.Xmlns + "dsp", dsp.NamespaceName),
                new XAttribute("relId", id), new XAttribute("minVer", SmartArtDiagram.NamespaceName)))));
        model = Encoding.UTF8.GetBytes(data.ToString(SaveOptions.DisableFormatting));
        var drawing = new XElement(dsp + "drawing", new XAttribute(XNamespace.Xmlns + "dsp", dsp.NamespaceName), new XElement(dsp + "spTree",
            new XElement(dsp + "nvGrpSpPr", new XElement(dsp + "cNvPr", new XAttribute("id", 0), new XAttribute("name", string.Empty)), new XElement(dsp + "cNvGrpSpPr")),
            new XElement(dsp + "grpSpPr")));
        return Encoding.UTF8.GetBytes(drawing.ToString(SaveOptions.DisableFormatting));
    }
}
