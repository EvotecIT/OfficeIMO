using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private const string RelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        internal void RemoveContentWithOwnedParts(OfficeXmlNode element, bool keepLeadingMarkup = false) {
            if (element.Parent.IsNone) return;
            var ids = new HashSet<string>(RelationshipIds(element), StringComparer.Ordinal);
            WordPartView? part = ids.Count == 0 ? null : WordPackageView.PartContaining(this, element);
            if (_ownedModel is { } model) {
                WordOwnedEdits.PrepareBodyEdit(model);
                model.MarkChanged();
            }
            if (keepLeadingMarkup) element.RemoveKeepingLeadingMarkup();
            else element.Remove();
            if (part == null) return;

            // Opaque and inactive markup can still reference a part.
            if (part.Root.Tree is { } tree) ids.RemoveWhere(id => WordElementIndex.ReferencesRelationship(tree, id));
            part.RemoveOwnedInlineAssetRelationships(ids);
        }

        private static IEnumerable<string> RelationshipIds(OfficeXmlNode root) {
            foreach (OfficeXmlNode node in root.DescendantElements().Prepend(root)) {
                foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                    if (attribute.NamespaceUri == RelationshipNamespace) yield return attribute.Value;
                }
            }
        }

    }
}
