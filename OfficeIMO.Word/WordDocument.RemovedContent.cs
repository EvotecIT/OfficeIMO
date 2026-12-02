using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private const string RelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        internal void RemoveContentWithOwnedParts(OfficeXmlNode element, bool keepLeadingMarkup = false) {
            if (element.SdkElement is OpenXmlElement sdk) {
                RemoveWithOwnedParts(sdk);
                return;
            }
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
            ids.ExceptWith(RelationshipIds(part.Root));
            part.RemoveOwnedInlineAssetRelationships(ids);
        }

        private static IEnumerable<string> RelationshipIds(OfficeXmlNode root) {
            foreach (OfficeXmlNode node in root.DescendantElements().Prepend(root)) {
                foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                    if (attribute.NamespaceUri == RelationshipNamespace) yield return attribute.Value;
                }
            }
        }

        /// <summary>Removes content and the related parts only it referenced.</summary>
        internal static void RemoveWithOwnedParts(OpenXmlElement element) {
            string[] ids = RelationshipIds(element).Distinct(StringComparer.Ordinal).ToArray();
            OpenXmlPartRootElement? root = element.Ancestors<OpenXmlPartRootElement>().FirstOrDefault();
            element.Remove();
            if (ids.Length == 0 || root?.OpenXmlPart is not { } part) return;

            var remaining = new HashSet<string>(RelationshipIds(root), StringComparer.Ordinal);
            foreach (string id in ids) {
                if (remaining.Contains(id)) continue;
                IdPartPair pair = part.Parts.FirstOrDefault(candidate => candidate.RelationshipId == id);
                if (pair.OpenXmlPart is { } child && WordPartView.IsInlineAssetRelationship(child.RelationshipType)) {
                    part.DeletePart(id);
                } else if (part.HyperlinkRelationships.FirstOrDefault(relationship => relationship.Id == id) is { } hyperlink) {
                    part.DeleteReferenceRelationship(hyperlink);
                } else if (part.ExternalRelationships.FirstOrDefault(relationship =>
                    relationship.Id == id && WordPartView.IsInlineAssetRelationship(relationship.RelationshipType)) is { } external) {
                    part.DeleteExternalRelationship(external);
                }
            }
        }

        private static IEnumerable<string> RelationshipIds(OpenXmlElement element) =>
            new[] { element }.Concat(element.Descendants())
                .SelectMany(node => node.GetAttributes())
                .Where(attribute => attribute.NamespaceUri == RelationshipNamespace && attribute.Value != null)
                .Select(attribute => attribute.Value!);
    }
}
