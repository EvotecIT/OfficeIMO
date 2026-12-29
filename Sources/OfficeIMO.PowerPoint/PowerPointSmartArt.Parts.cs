using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// The diagram parts of a SmartArt diagram, reached through the relationships of its slide part wherever the part
    /// is held. Their content is read and written as bytes, so a part keeps the exact markup it was saved with until an
    /// edit replaces it.
    /// </summary>
    public partial class PowerPointSmartArt {
        internal const string DiagramDataRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagramData";
        internal const string DiagramLayoutRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagramLayout";
        internal const string DiagramQuickStyleRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagramQuickStyle";
        internal const string DiagramColorsRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagramColors";
        internal const string DiagramDrawingRelationshipType = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing";

        private PowerPointPartRef HostPartRef => SlidePartRef;

        /// <summary>The frame's <c>dgm:relIds</c> at its place in the graphic data, as the data part is found.</summary>
        private OfficeXmlNode GraphicDataRelationshipIds => XmlElement
            .Child(OfficeXmlNamespaces.DrawingML, "graphic")
            .Child(OfficeXmlNamespaces.DrawingML, "graphicData")
            .Child(OfficeXmlNamespaces.Diagram, "relIds");

        /// <summary>The single <c>dgm:relIds</c> anywhere in the frame, or none; more than one throws.</summary>
        private OfficeXmlNode SingleRelationshipIds() =>
            XmlElement.ContentDescendants(OfficeXmlNamespaces.Diagram, "relIds").SingleOrDefault();

        /// <summary>The part a relationship of the slide targets when the relationship is of the given type.</summary>
        private bool TryGetDiagramPart(string? relationshipId, string relationshipType, out PowerPointPartRef part) {
            part = default;
            if (string.IsNullOrEmpty(relationshipId)
                || !HostPartRef.TryGetRelationship(relationshipId!, out PowerPointRelationship relationship)
                || relationship.IsExternal || relationship.TargetPart.IsNone
                || !string.Equals(OfficeXmlNamespaces.NormalizeRelationshipType(relationship.Type), relationshipType, StringComparison.Ordinal)) {
                return false;
            }
            part = relationship.TargetPart;
            return true;
        }

        private static byte[] ReadPartBytes(PowerPointPartRef part) => part.ReadBytes();

        private static void WritePartBytes(PowerPointPartRef part, byte[] bytes) => part.ReplaceBytes(bytes);

        private static string? ReadRootMarkup(PowerPointPartRef part) {
            OfficeXmlNode root = part.Root;
            return root.IsNone ? null : System.Text.Encoding.UTF8.GetString(root.OuterXml());
        }

        private static XDocument LoadPartXml(PowerPointPartRef part, LoadOptions options = LoadOptions.None) {
            using Stream stream = part.OpenContentStream(CancellationToken.None);
            return PowerPointXmlReader.LoadPackagePartXml(stream, options, part.Document?.ConfiguredPartCharacterLimit);
        }

        private static void WritePartXml(PowerPointPartRef part, XDocument document) =>
            WritePartBytes(part, SerializeXml(document));

        private static byte[] SerializeXml(XDocument document) {
            using var buffer = new MemoryStream();
            document.Save(buffer);
            return buffer.ToArray();
        }
    }
}
