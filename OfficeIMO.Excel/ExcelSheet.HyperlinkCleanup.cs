using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal void CleanupHyperlinkArtifacts() {
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            OfficeXmlNode hyperlinks = SelectedWorksheetMetadataChildren(worksheet, "hyperlinks").FirstOrDefault();
            if (hyperlinks.Exists) {
                RemoveDuplicateHyperlinkReferences(hyperlinks);
                var relationshipIds = new HashSet<string>(ExcelPartRef.WorksheetForMetadata(this).Hyperlinks()
                    .Select(relationship => relationship.Id), StringComparer.OrdinalIgnoreCase);

                foreach (OfficeXmlNode hyperlink in SelectedWorksheetMetadataChildren(hyperlinks, "hyperlink").ToList()) {
                    if (!IsValidHyperlinkReference(hyperlink.Attribute("ref")) || !IsValidHyperlinkTarget(hyperlink, relationshipIds)) {
                        hyperlink.Remove();
                    }
                }
            }

            KeepReferencedHyperlinkRelationships(worksheet);
        }

        private void RemoveDuplicateHyperlinkReferences(OfficeXmlNode hyperlinks) {
            var byReference = new Dictionary<string, OfficeXmlNode>(StringComparer.OrdinalIgnoreCase);
            List<OfficeXmlNode>? duplicates = null;

            foreach (OfficeXmlNode hyperlink in SelectedWorksheetMetadataChildren(hyperlinks, "hyperlink")) {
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

        private void KeepReferencedHyperlinkRelationships(OfficeXmlNode worksheet) {
            var referencedRelationshipIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            // Preserve relationships used by untouched fallback branches or extension markup.
            foreach (OfficeXmlNode hyperlink in worksheet.Descendants(WorksheetMarkup, "hyperlink")) {
                string? id = hyperlink.Attribute(OfficeXmlNamespaces.Relationships, "id");
                if (!string.IsNullOrWhiteSpace(id)) {
                    referencedRelationshipIds.Add(id!);
                }
            }

            ExcelPartRef.WorksheetForMetadata(this).RemoveUnreferencedHyperlinks(referencedRelationshipIds);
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
    }
}
