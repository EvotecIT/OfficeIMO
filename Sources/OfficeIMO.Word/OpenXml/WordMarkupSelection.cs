namespace OfficeIMO.Word.OpenXml;

/// <summary>Enumerates the content Word recognizes without changing the source markup.</summary>
internal static class WordMarkupSelection {
    internal static IEnumerable<OfficeXmlNode> Children(OfficeXmlNode parent) =>
        Walk(parent, descend: false);

    internal static OfficeXmlNode Child(OfficeXmlNode parent, int ns, string name) =>
        Children(parent).FirstOrDefault(child => child.Is(ns, name));

    internal static IEnumerable<OfficeXmlNode> Descendants(OfficeXmlNode parent) =>
        Walk(parent, descend: true);

    private static IEnumerable<OfficeXmlNode> Walk(OfficeXmlNode parent, bool descend) {
        var pending = new Stack<OfficeXmlNode>();
        OfficeXmlNode node = parent.FirstChild;
        while (node.Exists) {
            OfficeXmlNode next = node.NextSibling;
            if (next.Exists) pending.Push(next);
            if (node.Is(WordXml.Mc, "AlternateContent")) {
                node = WordAlternateContentResolver.SelectBranch(node).FirstChild;
            } else if (node.LocalName == "extLst") {
                node = default;
            } else {
                yield return node;
                node = descend ? node.FirstChild : default;
            }
            if (node.IsNone && pending.Count > 0) node = pending.Pop();
        }
    }
}
