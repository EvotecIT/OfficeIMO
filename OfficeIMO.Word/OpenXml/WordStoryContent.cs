namespace OfficeIMO.Word.OpenXml;

/// <summary>Walks the Word markup that a story exposes for editing or inspection.</summary>
internal static class WordStoryContent {
    /// <summary>Yields recognized descendants in document order, leaving extension lists and inactive branches opaque.</summary>
    internal static IEnumerable<OfficeXmlNode> Descendants(OfficeXmlNode root) {
        if (root.LocalName == "extLst") yield break;
        if (root.Is(WordXml.Mc, "AlternateContent")) root = WordAlternateContentResolver.SelectBranch(root);
        OfficeXmlNode node = root.FirstChild;
        while (node.Exists) {
            OfficeXmlNode next = default;
            if (node.Is(WordXml.Mc, "AlternateContent")) {
                next = WordAlternateContentResolver.SelectBranch(node).FirstChild;
            } else if (node.LocalName != "extLst" && WordXml.IsWordStoryMarkup(node)) {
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
