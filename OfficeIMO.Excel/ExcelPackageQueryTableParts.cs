using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    internal static class ExcelPackageQueryTableParts {
        private const string Relationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "queryTable";

        internal static IEnumerable<ExcelPartRef> ForOwner(ExcelPartRef owner) {
            foreach (var pair in owner.Parts) {
                if (pair.Part.RelationshipType is string relationship
                    && OfficeXmlNamespaces.NormalizeRelationshipType(relationship) == Relationship)
                    yield return pair.Part;
            }
        }

        internal static IEnumerable<ExcelPartRef> Enumerate(ExcelPartRef worksheetPart) {
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (ExcelPartRef part in ForOwner(worksheetPart)) {
                if (seen.Add(part.Name)) yield return part;
            }
            foreach (ExcelPartRef tablePart in worksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                foreach (ExcelPartRef part in ForOwner(tablePart)) {
                    if (seen.Add(part.Name)) yield return part;
                }
            }
        }

        internal static OfficeXmlNode ReadRoot(ExcelPartRef part) {
            if (part.Kind != ExcelPartKind.Extended) return part.Root;
            using Stream input = part.OpenRead();
            byte[] markup = OfficeStreamReader.ReadAllBytes(input);
            if (markup.Length == 0) return default;
            try {
                OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
                var root = new OfficeXmlNode(tree, tree.Root);
                return root.Is(OfficeXmlNamespaces.SpreadsheetML, "queryTable") ? root : default;
            } catch (Exception exception) when (exception is XmlException or InvalidDataException) {
                return default;
            }
        }

        internal static void SaveRoot(ExcelPartRef part, OfficeXmlNode root) {
            if (part.Kind == ExcelPartKind.Extended) part.Feed(root.OuterXmlPreservingMarkup());
            else part.SaveRoot();
        }

        internal static IEnumerable<OfficeXmlNode> Descendants(OfficeXmlNode queryTable) {
            OfficeXmlNode node = queryTable.FirstChild;
            while (node.Exists) {
                yield return node;
                if (node.FirstChild.Exists) {
                    node = node.FirstChild;
                    continue;
                }
                while (node != queryTable && node.NextSibling.IsNone) node = node.Parent;
                if (node == queryTable) yield break;
                node = node.NextSibling;
            }
        }
    }
}
