namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    // The linked entries of a table of contents carry the Hyperlink character style in the file, but Word draws them in
    // their paragraph's own look; only formatting set on the run itself still applies. A text box anchored in the table of
    // contents is not part of it.
    private static bool IsNativeTableOfContentsLinkRun(WordDocument document, NativeStyleLookupCache cache, OfficeXmlNode runProperties) {
        OfficeXmlNode link = runProperties.Ancestor(WordXml.W, "hyperlink");
        return link.Exists && (cache.TableOfContentsLinks ??= FindNativeTableOfContentsLinks(document)).Contains(link);
    }

    private static HashSet<OfficeXmlNode> FindNativeTableOfContentsLinks(WordDocument document) {
        var links = new HashSet<OfficeXmlNode>();
        var openFields = new Stack<(string Code, bool ShowsContents)>();
        // The text boxes that hold the open tables of contents, or no node for one in the text.
        var openContents = new Stack<OfficeXmlNode>();
        foreach (OfficeXmlNode element in document.BodyNode().DescendantElements()) {
            if (element.NamespaceId != WordXml.W) continue;
            switch (element.LocalName) {
                case "fldChar":
                    switch (element.WAttr("fldCharType")) {
                        case "begin":
                            openFields.Push((string.Empty, false));
                            break;
                        case "separate" when openFields.Count > 0: {
                            string code = openFields.Pop().Code.Trim();
                            bool contents = code.StartsWith("TOC", StringComparison.OrdinalIgnoreCase) &&
                                (code.Length == 3 || char.IsWhiteSpace(code[3]));
                            openFields.Push((code, contents));
                            if (contents) openContents.Push(element.Ancestor(WordXml.W, "txbxContent"));
                            break;
                        }
                        case "end" when openFields.Count > 0:
                            if (openFields.Pop().ShowsContents) openContents.Pop();
                            break;
                    }
                    break;
                case "instrText" when openFields.Count > 0: {
                    (string code, bool contents) = openFields.Pop();
                    openFields.Push((contents ? code : code + element.InnerText, contents));
                    break;
                }
                case "hyperlink" when openContents.Count > 0 && openContents.Contains(element.Ancestor(WordXml.W, "txbxContent")):
                    links.Add(element);
                    break;
            }
        }
        return links;
    }
}
