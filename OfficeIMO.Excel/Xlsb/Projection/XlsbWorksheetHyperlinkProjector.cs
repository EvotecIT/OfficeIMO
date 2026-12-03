using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Projects XLSB worksheet hyperlinks and validates their preservation contract.</summary>
    internal static class XlsbWorksheetHyperlinkProjector {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        internal static void Apply(ExcelSheet sheet, XlsbSheet sourceSheet) {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(sourceSheet);
            if (sourceSheet.Hyperlinks.Count == 0) return;

            OfficeXmlNode worksheet = XlsbWorksheetMarkup.Root(sheet);
            ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(sheet);
            Append(worksheet, sourceSheet.Hyperlinks, part.AddExternalHyperlink);
            sheet.EnsureWorksheetElementOrder();
            sheet.SaveWorksheetMetadata();
        }

        internal static void Append(OfficeXmlNode worksheet, IReadOnlyList<XlsbHyperlink> links,
            Func<Uri, string, string> addRelationship) {
            if (links.Count == 0) return;
            OfficeXmlNode hyperlinks = XlsbWorksheetMarkup.Append(worksheet, "hyperlinks");
            foreach (XlsbHyperlink source in links) {
                OfficeXmlNode hyperlink = XlsbWorksheetMarkup.Append(hyperlinks, "hyperlink");
                hyperlink.SetAttribute("ref", source.Range.ToA1Reference());
                if (source.IsExternal) {
                    var target = OfficeIMO.Excel.OpenXml.ExcelPartRef.ToUri(source.ExternalTarget!);
                    hyperlink.SetAttribute(OfficeXmlNamespaces.Relationships, "id",
                        addRelationship(target, source.RelationshipId));
                }
                if (!string.IsNullOrEmpty(source.Location)) hyperlink.SetAttribute("location", source.Location);
                if (!string.IsNullOrEmpty(source.Tooltip)) hyperlink.SetAttribute("tooltip", source.Tooltip);
                if (!string.IsNullOrEmpty(source.Display)) hyperlink.SetAttribute("display", source.Display);
            }
        }

        internal static bool Matches(ExcelSheet sheet, XlsbSheet sourceSheet) {
            OfficeXmlNode worksheet = XlsbWorksheetMarkup.Root(sheet);
            List<OfficeXmlNode> containers = worksheet.Children(Spreadsheet, "hyperlinks").ToList();
            var relationships = ExcelPartRef.WorksheetForMetadata(sheet).Hyperlinks().ToArray();
            if (sourceSheet.Hyperlinks.Count == 0) {
                return containers.Count == 0 && relationships.Length == 0;
            }
            if (containers.Count != 1) return false;

            OfficeXmlNode container = containers[0];
            if (container.HasAttributes || ExcelDocument.HasMiscellaneousPartChildren(container)) {
                return false;
            }
            List<OfficeXmlNode> actualLinks = container.Children(Spreadsheet, "hyperlink").ToList();
            int expectedExternalCount = sourceSheet.Hyperlinks.Count(link => link.IsExternal);
            if (actualLinks.Count != container.Children().Count
                || actualLinks.Count != sourceSheet.Hyperlinks.Count
                || relationships.Length != expectedExternalCount) {
                return false;
            }
            var relationshipsById = relationships.ToDictionary(relationship => relationship.Id, StringComparer.Ordinal);
            for (int index = 0; index < actualLinks.Count; index++) {
                OfficeXmlNode actual = actualLinks[index];
                XlsbHyperlink expected = sourceSheet.Hyperlinks[index];
                if (actual.FirstChild.Exists || ExcelDocument.HasMiscellaneousPartChildren(actual)
                    || actual.Attributes().Any(attribute => !IsSupportedAttribute(attribute))
                    || !string.Equals(actual.Attribute("ref"), expected.Range.ToA1Reference(), StringComparison.Ordinal)
                    || !MatchesOptional(actual.Attribute("location"), expected.Location)
                    || !MatchesOptional(actual.Attribute("tooltip"), expected.Tooltip)
                    || !MatchesOptional(actual.Attribute("display"), expected.Display)) {
                    return false;
                }

                string? relationshipId = actual.Attribute(OfficeXmlNamespaces.Relationships, "id");
                if (expected.IsExternal) {
                    if (string.IsNullOrWhiteSpace(relationshipId)
                        || !relationshipsById.TryGetValue(relationshipId!, out var relationship)
                        || !relationship.IsExternal
                        || !string.Equals(relationship.Target.OriginalString, expected.ExternalTarget, StringComparison.Ordinal)) {
                        return false;
                    }
                } else if (!string.IsNullOrWhiteSpace(relationshipId)) {
                    return false;
                }
            }

            return true;
        }

        private static bool IsSupportedAttribute(OfficeXmlAttribute attribute) {
            if (attribute.LocalName == "id") {
                return attribute.NamespaceUri == OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.Relationships);
            }
            return attribute.NamespaceUri.Length == 0 && attribute.LocalName is "ref" or "location" or "tooltip" or "display";
        }

        private static bool MatchesOptional(string? actual, string expected) {
            return string.Equals(actual ?? string.Empty, expected, StringComparison.Ordinal);
        }
    }
}
