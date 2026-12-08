using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        internal (string Layout, string Colors, string Style, string Data) AddPackageSmartArtParts(PowerPointPartRef slide,
            PowerPointSmartArtType type, IReadOnlyList<string> nodes, double aspectRatio) {
            OfficeOpcEditablePackage package = EditablePackage ?? throw new InvalidOperationException("The presentation is read-only.");
            string layoutXml = PowerPointSlide.CanonicalSmartArtLayoutMarkup(type, nodes.Count, aspectRatio);
            string directory = PartDirectory(PresentationPartRef.Name) + "graphics/";
            var parts = new List<CopiedSlidePart>(4);
            var links = new List<CopiedPartRelationship>(4);
            string layout = Plan("layout", "Layout", PowerPointSmartArt.DiagramLayoutRelationshipType,
                Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"utf-8\"?>" + layoutXml));
            string colors = Plan("colors", "Colors", PowerPointSmartArt.DiagramColorsRelationshipType,
                Encoding.UTF8.GetBytes(PowerPointSlide.SmartArtColorsDefinitionXml));
            string style = Plan("quickStyle", "Style", PowerPointSmartArt.DiagramQuickStyleRelationshipType,
                Encoding.UTF8.GetBytes(PowerPointSlide.SmartArtStyleDefinitionXml));
            string data = Plan("data", "Data", PowerPointSmartArt.DiagramDataRelationshipType,
                PowerPointSlide.CreateSmartArtDataBytes(type, nodes));

            WriteDuplicatedSlideParts(package, parts);
            foreach (CopiedPartRelationship link in links)
                package.AddRelationship(slide.Name, link.Type, link.Target, id: link.Id);
            PackageStructureChanged();
            return (layout, colors, style, data);

            string Plan(string stem, string kind, string relationshipType, byte[] bytes) {
                string contentType = "application/vnd.openxmlformats-officedocument.drawingml.diagram" + kind + "+xml";
                string path = NextPartName(package, contentType, directory + stem, ".xml");
                string id = OfficeOpcEditablePackage.RandomRelationshipId();
                parts.Add(new CopiedSlidePart(path, contentType, bytes, Array.Empty<CopiedPartRelationship>()));
                links.Add(new CopiedPartRelationship(id, relationshipType, path, false));
                return id;
            }
        }
    }
}
