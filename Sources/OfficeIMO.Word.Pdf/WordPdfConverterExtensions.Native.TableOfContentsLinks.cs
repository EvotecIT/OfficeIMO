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
        var openFields = new Stack<(System.Text.StringBuilder? Code, OfficeXmlNode? Context)>();
        // The text boxes that hold the open tables of contents, or no node for one in the text.
        var openContents = new Dictionary<OfficeXmlNode, int>();
        foreach (OfficeXmlNode element in document.BodyNode().DescendantElements()) {
            if (element.NamespaceId != WordXml.W) continue;
            switch (element.LocalName) {
                case "fldChar":
                    switch (element.WAttr("fldCharType")) {
                        case "begin":
                            openFields.Push((new System.Text.StringBuilder(), null));
                            break;
                        case "separate" when openFields.Count > 0: {
                            if (openFields.Peek().Code is not { } instruction) break;
                            openFields.Pop();
                            string code = instruction.ToString().Trim();
                            bool contents = code.StartsWith("TOC", StringComparison.OrdinalIgnoreCase) &&
                                (code.Length == 3 || char.IsWhiteSpace(code[3]));
                            OfficeXmlNode? context = contents ? element.Ancestor(WordXml.W, "txbxContent") : null;
                            openFields.Push((null, context));
                            if (context is { } key) {
                                openContents.TryGetValue(key, out int count);
                                openContents[key] = count + 1;
                            }
                            break;
                        }
                        case "end" when openFields.Count > 0:
                            if (openFields.Pop().Context is { } closed && --openContents[closed] == 0)
                                openContents.Remove(closed);
                            break;
                    }
                    break;
                case "instrText" when openFields.Count > 0: {
                    openFields.Peek().Code?.Append(element.InnerText);
                    break;
                }
                case "hyperlink" when openContents.Count > 0 && openContents.ContainsKey(element.Ancestor(WordXml.W, "txbxContent")):
                    links.Add(element);
                    break;
            }
        }
        return links;
    }
}
