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

    private static OfficeXmlNode SelectedBranch(OfficeXmlNode alternate) {
        foreach (OfficeXmlNode choice in alternate.Children(Mc, "Choice")) {
            string? requires = choice.Attribute("Requires");
            if (string.IsNullOrWhiteSpace(requires)) continue;
            string[] prefixes = requires!.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
            if (prefixes.All(prefix => IsUnderstood(choice, prefix))) return choice;
        }
        return alternate.Child(Mc, "Fallback");
    }

    private static bool IsUnderstood(OfficeXmlNode element, string prefix) {
        for (OfficeXmlNode scope = element; scope.Exists; scope = scope.Parent) {
            string? ns = scope.Attribute(OfficeXmlNamespaces.Xmlns, prefix);
            if (ns != null) return OfficeXmlNamespaces.TryGetKnownId(ns, out int id) && OfficeXmlNamespaces.IsEcma376(id);
        }
        return false;
    }
}
