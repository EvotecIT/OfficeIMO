using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// Projects an owned story's paragraphs into their editable run, field, and inline object handles.
/// </summary>
internal static class WordOwnedParagraphs {
    private const int W = OfficeXmlNamespaces.WordprocessingML;

    internal static bool IsRunningStory(OfficeXmlTree? tree) => tree != null &&
        (tree.IsElement(tree.Root, W, "hdr") || tree.IsElement(tree.Root, W, "ftr"));

    internal static bool HasFootnotes(WordPackageModel model) {
        var body = new OfficeXmlNode(model.Document, model.Body);
        if (WordFieldInventory.EnumerateFieldContent(body).Any(node => node.Is(W, "footnoteReference"))) return true;
        const string relationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "footnotes";
        foreach (string name in WordOwnedSave.RelatedParts(model, relationship)) {
            OfficeXmlTree tree = model.Package.GetXml(name);
            var notes = new OfficeXmlNode(tree, tree.Root);
            foreach (OfficeXmlNode note in notes.Children(W, "footnote")) {
                if (!note.HasAttribute(W, "type")) return true;
            }
        }
        return false;
    }
    private const int NoNode = OfficeXmlTree.NoNode;

    internal static List<WordParagraph> CollectStory(WordDocument document, OfficeXmlTree tree, int root) =>
        CollectRegion(document, tree, tree.FirstChildOf(root), NoNode);

    internal static List<WordParagraph> ProjectParagraph(WordDocument document, OfficeXmlNode paragraph) {
        OfficeXmlTree tree = paragraph.Tree ?? throw new ArgumentException("The paragraph does not belong to the owned story.", nameof(paragraph));
        var paragraphs = new List<WordParagraph>();
        AppendParagraph(document, tree, paragraph.Node, paragraphs);
        return paragraphs;
    }

    internal static List<WordParagraph> CollectRegion(WordDocument document, OfficeXmlTree tree, int first, int stop) {
        int count = 0;
        for (int child = first; child != NoNode && child != stop; child = tree.NextSiblingOf(child)) count++;
        var paragraphs = new List<WordParagraph>(count);
        for (int child = first; child != NoNode && child != stop; child = tree.NextSiblingOf(child)) {
            if (!tree.IsElement(child, W, "p")) continue;
            if (IsPureSectionBreak(tree, child)) continue;
            AppendParagraph(document, tree, child, paragraphs);
        }
        return paragraphs;
    }

    // Page galleries have flat marker runs. Use the same wrappers as the authored
    // fields, without opening their running story just to return its paragraph.
    internal static List<WordParagraph> ProjectPageNumberParagraphs(WordDocument document, OfficeXmlNode content) {
        var paragraphs = new List<WordParagraph>();
        foreach (OfficeXmlNode paragraph in content.Children(W, "p")) {
            List<OfficeXmlNode>? fieldRuns = null;
            foreach (OfficeXmlNode child in paragraph.Children()) {
                if (child.Is(W, "fldSimple")) {
                    paragraphs.Add(WordParagraph.CreateOwnedField(document, paragraph, child, runs: null));
                } else if (child.Is(W, "r")) {
                    string? marker = child.Child(W, "fldChar").Attribute(W, "fldCharType");
                    if (fieldRuns != null) {
                        fieldRuns.Add(child);
                        if (marker == "end") {
                            paragraphs.Add(WordParagraph.CreateOwnedField(document, paragraph, default, fieldRuns));
                            fieldRuns = null;
                        }
                    } else if (marker == "begin" &&
                        (paragraph.FirstChild != child || child.NextSibling.Exists)) {
                        fieldRuns = new List<OfficeXmlNode> { child };
                    } else {
                        paragraphs.Add(WordParagraph.CreateOwned(document, paragraph.Tree!, paragraph.Node, child.Node));
                    }
                }
            }
        }
        return paragraphs;
    }

    private static bool IsPureSectionBreak(OfficeXmlTree tree, int paragraph) {
        int properties = tree.FindChild(paragraph, W, "pPr");
        if (properties == NoNode || tree.FindChild(properties, W, "sectPr") == NoNode) return false;
        for (int child = tree.FirstChildOf(paragraph); child != NoNode; child = tree.NextSiblingOf(child)) {
            if (tree.KindOf(child) == OfficeXmlTreeNodeKind.Element && child != properties) return false;
        }
        for (int child = tree.FirstChildOf(properties); child != NoNode; child = tree.NextSiblingOf(child)) {
            if (tree.KindOf(child) == OfficeXmlTreeNodeKind.Element && !tree.IsElement(child, W, "sectPr")) return false;
        }
        return true;
    }

    private static void AppendParagraph(WordDocument document, OfficeXmlTree tree, int paragraph, List<WordParagraph> list) {
        int first = NextElement(tree, tree.FirstChildOf(paragraph));
        if (first == NoNode) {
            list.Add(WordParagraph.CreateOwned(document, tree, paragraph));
            return;
        }
        int second = NextElement(tree, tree.NextSiblingOf(first));
        if (second == NoNode) {
            if (tree.IsElement(first, W, "r")) {
                list.Add(WordParagraph.CreateOwned(document, tree, paragraph, first));
                return;
            }
            if (tree.IsElement(first, W, "pPr")) {
                list.Add(WordParagraph.CreateOwned(document, tree, paragraph));
                return;
            }
        } else if (tree.IsElement(first, W, "pPr") && tree.IsElement(second, W, "r")
            && NextElement(tree, tree.NextSiblingOf(second)) == NoNode) {
            list.Add(WordParagraph.CreateOwned(document, tree, paragraph, second));
            return;
        }

        var paragraphNode = new OfficeXmlNode(tree, paragraph);
        List<OfficeXmlNode>? fieldRuns = null;
        foreach (OfficeXmlNode child in paragraphNode.SelectedChildren()) AppendInline(child, depth: 0);

        void AppendInline(OfficeXmlNode element, int depth) {
            if (depth >= 128) throw new InvalidDataException("Word inline content exceeds the supported depth.");
            if (element.NamespaceId == OfficeXmlNamespaces.Math && element.LocalName is "oMath" or "oMathPara") {
                list.Add(WordParagraph.CreateOwnedEquation(document, tree, paragraph, element.Node));
                return;
            }
            if (element.NamespaceId != W) return;
            switch (element.LocalName) {
                case "r":
                    string? marker = element.WChild("fldChar").Attribute(W, "fldCharType");
                    if (fieldRuns != null) {
                        fieldRuns.Add(element);
                        if (marker == "end") {
                            list.Add(WordParagraph.CreateOwnedField(document, paragraphNode, default, fieldRuns));
                            fieldRuns = null;
                        }
                    } else if (marker == "begin") {
                        fieldRuns = new List<OfficeXmlNode> { element };
                    } else {
                        list.Add(WordParagraph.CreateOwned(document, tree, paragraph, element.Node));
                    }
                    break;
                case "ins":
                case "moveTo":
                case "customXml":
                    foreach (OfficeXmlNode child in element.SelectedChildren()) AppendInline(child, depth + 1);
                    break;
                case "bookmarkStart":
                    list.Add(WordParagraph.CreateOwned(document, tree, paragraph, bookmark: element.Node));
                    break;
                case "hyperlink":
                    list.Add(WordParagraph.WrapHyperlink(document, paragraphNode, element));
                    break;
                case "sdt":
                    list.Add(WordParagraph.CreateOwnedContentControl(document, tree, paragraph, element.Node));
                    break;
                case "fldSimple":
                    list.Add(WordParagraph.CreateOwnedField(document, paragraphNode, element, runs: null));
                    break;
            }
        }
    }

    private static int NextElement(OfficeXmlTree tree, int node) {
        while (node != NoNode && tree.KindOf(node) != OfficeXmlTreeNodeKind.Element) node = tree.NextSiblingOf(node);
        return node;
    }

    /// <summary>
    /// Appends a paragraph to the body before its final section properties, as <see cref="WordDocument.AddParagraph(string)"/>
    /// does on the SDK path: <c>w:pPr</c> first, then a run with the text when there is text.
    /// </summary>
    internal static WordParagraph AddParagraph(WordDocument document, WordPackageModel model, bool withRun) {
        WordOwnedEdits.PrepareBodyEdit(model);
        return AddParagraph(document, model, withRun, FinalSectionProperties(model.Document, model.Body));
    }

    internal static WordParagraph AddParagraph(WordDocument document, WordPackageModel model, bool withRun, int boundary) {
        WordOwnedEdits.PrepareBodyEdit(model);
        OfficeXmlTree tree = model.Document;
        int body = model.Body;
        int paragraph = tree.CreateElement(W, "p");
        tree.Append(paragraph, tree.CreateElement(W, "pPr"));
        int run = NoNode;
        if (withRun) {
            run = tree.CreateElement(W, "r");
            tree.Append(paragraph, run);
        }
        tree.InsertBefore(body, paragraph, boundary);
        model.MarkChanged();
        return WordParagraph.CreateOwned(document, tree, paragraph, run);
    }

    // The final section properties, moved to the end of the body first when something follows them.
    private static int FinalSectionProperties(OfficeXmlTree tree, int body) {
        int last = WordOwnedSave.LastElementChild(tree, body);
        if (last != NoNode && tree.IsElement(last, W, "sectPr")) return last;
        int sectPr = NoNode;
        for (int child = tree.FirstChildOf(body); child != NoNode; child = tree.NextSiblingOf(child)) {
            if (tree.IsElement(child, W, "sectPr")) sectPr = child;
        }
        if (sectPr == NoNode) return NoNode;
        tree.Remove(sectPr);
        tree.Append(body, sectPr);
        return sectPr;
    }
}
