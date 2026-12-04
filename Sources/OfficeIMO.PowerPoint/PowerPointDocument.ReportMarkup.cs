using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private static IEnumerable<OfficeXmlNode> ReportDescendants(OfficeXmlNode root, int namespaceId, string name) =>
        ReportDescendants(root).Where(node => node.Is(namespaceId, name));

    // Package reports account for content stored in every compatibility branch.
    // Extension lists contain producer metadata and do not contribute typed content.
    private static IEnumerable<OfficeXmlNode> ReportDescendants(OfficeXmlNode root) {
        for (OfficeXmlNode node = root.FirstChild; node.Exists;
             node = NextFeatureElement(node, root, descend: node.LocalName != "extLst")) {
            yield return node;
        }
    }
}
