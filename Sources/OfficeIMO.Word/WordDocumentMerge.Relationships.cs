using static OfficeIMO.Word.OpenXml.WordXml;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    internal sealed partial class WordDocumentMerge {
        private const int MaximumPartCopyDepth = 128;
        private const string RelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        /// <summary>
        /// Points relationship attributes (r:id, r:embed, ...) of imported content at copies of the source parts,
        /// hyperlinks and external targets in the destination container.
        /// </summary>
        private void RemapRelationshipIds(OfficeXmlNode element, WordPartView source, WordPartView destination) {
            if (!_relationshipMaps.TryGetValue((source.PartName, destination.PartName), out Dictionary<string, string>? map)) {
                map = new Dictionary<string, string>(StringComparer.Ordinal);
                _relationshipMaps[(source.PartName, destination.PartName)] = map;
            }

            Remap(element);
            foreach (OfficeXmlNode child in EnumerateImportedReferences(element)) Remap(child);

            void Remap(OfficeXmlNode node) {
                RemapAttributes(node);
                if (!node.Is(A, "blip")) return;

                // The SVG part is an explicit dependency of a DrawingML picture. Resolve that relationship
                // at its schema position and leave other extension content opaque.
                foreach (OfficeXmlNode svgExtension in node.Child(A, "extLst").Children(A, "ext")) {
                    OfficeXmlNode svg = svgExtension.Child("http://schemas.microsoft.com/office/drawing/2016/SVG/main", "svgBlip");
                    if (svg.Exists) RemapAttributes(svg);
                    const string Drawing2010 = "http://schemas.microsoft.com/office/drawing/2010/main";
                    OfficeXmlNode imageProperties = svgExtension.Child(Drawing2010, "imgProps");
                    foreach (OfficeXmlNode layer in imageProperties.Children()) {
                        if (layer.Is(Drawing2010, "imgLayer")) RemapAttributes(layer);
                    }
                }
            }

            void RemapAttributes(OfficeXmlNode node) {
                if (!WordXmlNodes.AnyAttribute(node, static (_, ns, _) => ns == RelationshipNamespace)) return;
                foreach (WordXmlAttribute attribute in WordXmlNodes.Attributes(node)) {
                    if (attribute.NamespaceUri != RelationshipNamespace || string.IsNullOrEmpty(attribute.Value)) continue;
                    string newId = EnsureRelationship(attribute.Value, source, destination, map);
                    if (newId != attribute.Value)
                        WordXmlNodes.SetAttribute(node, attribute.Prefix, attribute.NamespaceUri, attribute.LocalName, newId);
                }
            }
        }

        private string EnsureRelationship(string relationshipId, WordPartView source, WordPartView destination, Dictionary<string, string> map) {
            if (map.TryGetValue(relationshipId, out string? mapped)) return mapped;
            string newId = OwnedEnsureRelationship(relationshipId, source.PartName, destination.PartName);
            map[relationshipId] = newId;
            return newId;
        }

        private WordPartView EnsureDestinationStory(string relationship) => OwnedEnsureDestinationStory(relationship);
    }
}
