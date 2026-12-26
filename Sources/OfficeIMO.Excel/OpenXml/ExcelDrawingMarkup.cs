using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.OpenXml;

internal static class ExcelDrawingMarkup {
    private const int Mc = OfficeXmlNamespaces.MarkupCompatibility;

    internal static IEnumerable<OfficeXmlNode> Descendants(OfficeXmlNode parent, bool includeIgnoredMarkup = false) =>
        Walk(parent, descend: true, includeIgnoredMarkup);

    internal static IEnumerable<OfficeXmlNode> Children(OfficeXmlNode parent) =>
        Walk(parent, descend: false, includeIgnoredMarkup: false);

    internal static bool IsWorksheetPicture(OfficeXmlNode node) =>
        node.Is(OfficeXmlNamespaces.SpreadsheetML, "picture");

    // Walks live markup without flattening the selected branch or writing back to the part.
    private static IEnumerable<OfficeXmlNode> Walk(OfficeXmlNode parent, bool descend, bool includeIgnoredMarkup) {
        var pending = new Stack<OfficeXmlNode>();
        OfficeXmlNode node = parent.FirstChild;
        while (node.Exists) {
            OfficeXmlNode next = node.NextSibling;
            if (next.Exists) pending.Push(next);
            if (!includeIgnoredMarkup && node.Is(Mc, "AlternateContent")) {
                node = SelectedBranch(node).FirstChild;
            } else if (!includeIgnoredMarkup && node.LocalName == "extLst") {
                node = default;
            } else {
                yield return node;
                node = descend ? node.FirstChild : default;
            }
            if (node.IsNone && pending.Count > 0) node = pending.Pop();
        }
    }

    internal static OfficeXmlNode Child(OfficeXmlNode parent, int ns, string name) =>
        Children(parent).FirstOrDefault(child => child.Is(ns, name));

    // Drawings are read as ECMA-376 markup, so an Office-extension choice falls back. Excel leaves that fallback empty
    // for objects older versions cannot show; the extension choice is then the only copy of the object.
    private static OfficeXmlNode SelectedBranch(OfficeXmlNode alternate) {
        if (alternate.Tree is not { } tree) return default;
        var branch = new OfficeXmlNode(tree, OfficeMarkupCompatibility.SelectBranch(tree, alternate.Node, OfficeMarkupCompatibility.IsEcma376));
        return branch.FirstChild.Exists ? branch
            : new OfficeXmlNode(tree, OfficeMarkupCompatibility.SelectBranch(tree, alternate.Node, static required =>
                OfficeMarkupCompatibility.IsEcma376(required)
                || required?.StartsWith("http://schemas.microsoft.com/office/", StringComparison.Ordinal) == true));
    }
}
