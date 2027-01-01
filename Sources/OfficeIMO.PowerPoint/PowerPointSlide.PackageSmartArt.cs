using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private PowerPointSmartArt? TryAddPackageSmartArt(PowerPointSmartArtType type, IReadOnlyList<string> nodes,
            long left, long top, long width, long height) {
            if (OwnerDocument is not { } document || !TryGetEditablePackageShapeTree(out OfficeXmlTree tree, out int container) ||
                !TryGetPackageMaxShapeId(out _)) return null;

            uint id = AllocateShapeId();
            string name = GenerateUniqueName("SmartArt");
            var relationships = document.AddPackageSmartArtParts(PartRef, type, nodes);
            const int p = OfficeXmlNamespaces.PresentationML;
            const int a = OfficeXmlNamespaces.DrawingML;
            const int dgm = OfficeXmlNamespaces.Diagram;
            const int r = OfficeXmlNamespaces.Relationships;
            OfficeXmlNode shapeTree = new(tree, container);
            OfficeXmlNode frame = shapeTree.CreateElement(p, "graphicFrame");
            OfficeXmlNode nonVisual = frame.AppendNew(p, "nvGraphicFramePr");
            OfficeXmlNode drawing = nonVisual.AppendNew(p, "cNvPr");
            drawing.SetUInt32Attribute("id", id);
            drawing.SetAttribute("name", name);
            nonVisual.AppendNew(p, "cNvGraphicFramePr").AppendNew(a, "graphicFrameLocks").SetAttribute("noChangeAspect", "1");
            nonVisual.AppendNew(p, "nvPr");
            OfficeXmlNode transform = frame.AppendNew(p, "xfrm");
            OfficeXmlNode offset = transform.AppendNew(a, "off");
            offset.SetInt64Attribute("x", left);
            offset.SetInt64Attribute("y", top);
            OfficeXmlNode extent = transform.AppendNew(a, "ext");
            extent.SetInt64Attribute("cx", width);
            extent.SetInt64Attribute("cy", height);
            OfficeXmlNode graphic = frame.AppendNew(a, "graphic").AppendNew(a, "graphicData");
            graphic.SetAttribute("uri", OfficeXmlNamespaces.KnownUri(dgm)!);
            OfficeXmlNode ids = graphic.AppendNew(dgm, "relIds");
            ids.SetAttribute(r, "lo", relationships.Layout);
            ids.SetAttribute(r, "qs", relationships.Style);
            ids.SetAttribute(r, "cs", relationships.Colors);
            ids.SetAttribute(r, "dm", relationships.Data);
            InsertDrawingShape(tree, container, frame.Node);
            PowerPointSmartArt smartArt = TrackShape(new PowerPointSmartArt(this, tree, frame.Node));
            smartArt.TryRefreshCachedDrawing();
            return smartArt;
        }
    }
}
