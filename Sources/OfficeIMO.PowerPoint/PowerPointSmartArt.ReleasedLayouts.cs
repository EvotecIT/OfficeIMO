using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSmartArt {
        /// <summary>
        /// Whether a layout is one that version 4.0 or 4.1 wrote. Those placed every item by its own numbered node, so the
        /// digest leaves out the numbers and positions, and the number of items is compared by itself.
        /// </summary>
        private static bool TryFindReleasedLayout(XElement layout, int nodeCount, out PowerPointSmartArtType type) {
            if (!ReleasedLayoutDigests.TryGetValue(DigestReleasedLayout(layout), out type)) return false;
            bool numbered = type is not (PowerPointSmartArtType.BasicProcess or PowerPointSmartArtType.BasicCycle
                or PowerPointSmartArtType.BasicRelationship);
            return !numbered || layout.Descendants(DiagramNamespace + "alg").Count(algorithm => (string?)algorithm.Attribute("type") == "tx") == nodeCount;
        }

        /// <summary>
        /// Gives an edited diagram the current definition of its layout when it still has the one of version 4.0 or 4.1,
        /// from which PowerPoint draws items over each other.
        /// </summary>
        private void ReplaceReleasedLayout(int nodeCount) {
            if (!TryGetDiagramPart(GraphicDataRelationshipIds.Attribute(OfficeXmlNamespaces.Relationships, "lo"),
                    DiagramLayoutRelationshipType, out PowerPointPartRef part)) return;
            XElement? layout;
            try {
                layout = LoadPartXml(part).Root;
            } catch (Exception exception) when (IsUnreadable(exception)) {
                // The labels are already changed, and a layout that can't be read isn't one of those versions.
                return;
            }
            if (layout?.Name == DiagramNamespace + "layoutDef" && TryFindReleasedLayout(layout, nodeCount, out PowerPointSmartArtType type)) {
                WritePartXml(part, XDocument.Parse(CanonicalLayoutDefinitionXml(type, nodeCount)));
            }
        }

        private static readonly Dictionary<string, PowerPointSmartArtType> ReleasedLayoutDigests = new(StringComparer.Ordinal) {
            ["2413F946C91C0C8D94950331D6DE1AE26C0867B02104E80F2C09FD40258DD692"] = PowerPointSmartArtType.BasicProcess,
            // A hierarchy of a single item has no connectors.
            ["1B5AF0290BB70DB7FE2CF3F138AE2730E3F8BC5EA07741C31D7D6690401EF492"] = PowerPointSmartArtType.BasicHierarchy,
            ["A4BCEA5D33AC9ADAE572AF4AB3B924BDB89B245FF7ACED913294F5F9572478B1"] = PowerPointSmartArtType.BasicHierarchy,
            ["08882DB19A0C36CEDE3FE7EAEABE482E1CED3A005A034B9327D8C284530D396D"] = PowerPointSmartArtType.BasicCycle,
            ["61E5B114A9A22D4CD7A870CE2690289F7806CA2298DB8170060E17D9DC59A434"] = PowerPointSmartArtType.BasicList,
            ["4EEBBCC11564DE3A56D2D728652D371BB746B4606CE75D0969DB80A58EE4E545"] = PowerPointSmartArtType.BasicMatrix,
            ["20004C0BC71F6AA52029114BACBE1EAFCA1AA0F47D8F1015DD52E8599F100FC8"] = PowerPointSmartArtType.BasicPyramid,
            ["9D1310440F242283E561F1046980B27FB6237C1E4336DCBFD4ADBE8E2DA62E18"] = PowerPointSmartArtType.BasicRelationship,
            ["61ECEA8122D08870A4434BBCABA57FB8DB4C198BAE4CBB262BB5A06EC34962D8"] = PowerPointSmartArtType.ChevronProcess,
            ["D250DE142744D20388B8B8CDE3E4E2AE9139E10554F3F894AD660CA471177232"] = PowerPointSmartArtType.VerticalProcess,
            ["A2C90A41312EFC41280CBC5D5A9A891CC65551C0ED03ED79F97F627402418C71"] = PowerPointSmartArtType.HorizontalList,
        };

        private static string DigestReleasedLayout(XElement layout) {
            var parts = new SortedSet<string>(StringComparer.Ordinal);
            foreach (XElement element in layout.DescendantsAndSelf()) {
                string? type = (string?)element.Attribute("type");
                bool numbered = ((string?)element.Attribute("forName"))?.Any(IsDigit) == true;
                parts.Add(element.Name + " " + string.Join(" ", element.Attributes()
                    .Where(attribute => !attribute.IsNamespaceDeclaration && attribute.Name != "st"
                        && !(attribute.Name == "fact" && numbered) && !(attribute.Name == "val" && type == "ar"))
                    .Select(attribute => attribute.Name + "=" + (attribute.Name.LocalName is "name" or "forName"
                        || type is "srcNode" or "dstNode" ? string.Concat(attribute.Value.Where(character => !IsDigit(character))) : attribute.Value))
                    .OrderBy(text => text, StringComparer.Ordinal)));
            }
            byte[] hash = OfficeRuntimeCompatibility.HashSha256(Encoding.UTF8.GetBytes(string.Join("\n", parts)));
            return OfficeRuntimeCompatibility.ToHexString(hash);

            static bool IsDigit(char character) => character is >= '0' and <= '9';
        }
    }
}
