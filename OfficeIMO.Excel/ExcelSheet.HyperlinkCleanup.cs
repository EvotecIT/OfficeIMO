using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal void CleanupHyperlinkArtifacts() {
            OfficeXmlNode hyperlinks = WorksheetMetadataRoot.Child(WorksheetMarkup, "hyperlinks");
            if (hyperlinks.IsNone) {
                CleanupUnreferencedHyperlinkRelationships(new HashSet<string>(StringComparer.OrdinalIgnoreCase));
                return;
            }

            RemoveDuplicateHyperlinkReferences(hyperlinks);
            var relationshipIds = new HashSet<string>(ExcelPartRef.WorksheetForMetadata(this).Hyperlinks()
                .Select(relationship => relationship.Id), StringComparer.OrdinalIgnoreCase);

            foreach (OfficeXmlNode hyperlink in hyperlinks.Children(WorksheetMarkup, "hyperlink").ToList()) {
                if (!IsValidHyperlinkReference(hyperlink.Attribute("ref")) || !IsValidHyperlinkTarget(hyperlink, relationshipIds)) {
                    hyperlink.Remove();
                }
            }

            CleanupUnreferencedHyperlinkRelationships(BuildReferencedRelationshipIdSet(hyperlinks));
        }

        private void RemoveDuplicateHyperlinkReferences(OfficeXmlNode hyperlinks) {
            var byReference = new Dictionary<string, OfficeXmlNode>(StringComparer.OrdinalIgnoreCase);
            List<OfficeXmlNode>? duplicates = null;

            foreach (var hyperlink in hyperlinks.Children(WorksheetMarkup, "hyperlink")) {
                string? reference = hyperlink.Attribute("ref");
                if (string.IsNullOrWhiteSpace(reference)) {
                    continue;
                }

                if (byReference.TryGetValue(reference!, out var previous)) {
                    (duplicates ??= new List<OfficeXmlNode>()).Add(previous);
                }

                byReference[reference!] = hyperlink;
            }

            if (duplicates == null) {
                return;
            }

            foreach (var duplicate in duplicates) {
                duplicate.Remove();
            }
        }

        private static HashSet<string> BuildReferencedRelationshipIdSet(OfficeXmlNode hyperlinks) {
            var referencedRelationshipIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var hyperlink in hyperlinks.Children(WorksheetMarkup, "hyperlink")) {
                string? id = hyperlink.Attribute(OfficeXmlNamespaces.Relationships, "id");
                if (!string.IsNullOrWhiteSpace(id)) {
                    referencedRelationshipIds.Add(id!);
                }
            }

            return referencedRelationshipIds;
        }

        private static bool IsValidHyperlinkReference(string? reference) {
            if (string.IsNullOrWhiteSpace(reference)) {
                return false;
            }

            foreach (ReferenceListPart part in SplitReferenceList(reference!.Trim())) {
                if (!TryParseReference(part, out _)) {
                    return false;
                }
            }

            return true;
        }

        private static bool IsValidHyperlinkTarget(OfficeXmlNode hyperlink, HashSet<string> relationshipIds) {
            string? relationshipId = hyperlink.Attribute(OfficeXmlNamespaces.Relationships, "id");
            if (!string.IsNullOrWhiteSpace(relationshipId)) {
                return relationshipIds.Contains(relationshipId!);
            }

            return !string.IsNullOrWhiteSpace(hyperlink.Attribute("location"));
        }

        private void CleanupUnreferencedHyperlinkRelationships(HashSet<string> referencedRelationshipIds) {
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            foreach (var relationship in worksheet.Hyperlinks().ToArray()) {
                if (!referencedRelationshipIds.Contains(relationship.Id)) worksheet.RemoveHyperlink(relationship.Id);
            }
        }
    }
}
