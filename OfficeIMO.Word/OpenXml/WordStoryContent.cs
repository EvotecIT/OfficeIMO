namespace OfficeIMO.Word.OpenXml;

/// <summary>Walks the Word markup that a story exposes for editing or inspection.</summary>
internal static class WordStoryContent {
    /// <summary>Whether the element carries story text, including field instructions and equation text.</summary>
    internal static bool IsText(OfficeXmlNode node) => node.NamespaceId == WordXml.W
        ? node.LocalName is "t" or "instrText" or "delText" or "delInstrText"
        : node.NamespaceId is WordXml.M or WordXml.A && node.LocalName == "t";

    /// <summary>Whether a subtree carries extension or compatibility markup that edits need to keep.</summary>
    internal static bool HasOpaqueMarkup(OfficeXmlNode root) =>
        IsOpaque(root) || root.DescendantElements().Any(IsOpaque);

    private static bool IsOpaque(OfficeXmlNode node) =>
        node.LocalName == "extLst" || node.Is(WordXml.Mc, "AlternateContent") || !WordXml.IsWordStoryMarkup(node);

    /// <summary>Yields recognized descendants in document order, leaving extension lists and inactive branches opaque.</summary>
    internal static IEnumerable<OfficeXmlNode> Descendants(OfficeXmlNode root, bool traverseOpaqueWrappers = false) {
        if (root.LocalName == "extLst") yield break;
        if (root.Is(WordXml.Mc, "AlternateContent")) root = WordAlternateContentResolver.SelectBranch(root);
        OfficeXmlNode node = root.FirstChild;
        while (node.Exists) {
            OfficeXmlNode next = default;
            if (node.Is(WordXml.Mc, "AlternateContent")) {
                next = WordAlternateContentResolver.SelectBranch(node).FirstChild;
            } else if (node.LocalName != "extLst" && (traverseOpaqueWrappers || WordXml.IsWordStoryMarkup(node))) {
                yield return node;
                next = node.FirstChild;
            }

            if (next.IsNone) {
                for (OfficeXmlNode ancestor = node; ancestor.Exists && ancestor != root; ancestor = ancestor.Parent) {
                    // The siblings of the selected branch are inactive.
                    if (ancestor.Is(WordXml.Mc, "Choice") || ancestor.Is(WordXml.Mc, "Fallback")) continue;
                    next = ancestor.NextSibling;
                    if (next.Exists) break;
                }
            }

            node = next;
        }
    }
}
