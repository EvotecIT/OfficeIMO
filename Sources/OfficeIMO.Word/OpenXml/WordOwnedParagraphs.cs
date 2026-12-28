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

    // Page galleries and simple running stories use flat marker runs. Project their field
    // paragraphs straight from the owned tree.
    internal static List<WordParagraph> ProjectFlatFieldParagraphs(WordDocument document, OfficeXmlNode content) {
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
            if (tree.IsElement(first, W, "r") && tree.FindChild(first, W, "fldChar") == NoNode) {
                list.Add(WordParagraph.CreateOwned(document, tree, paragraph, first));
                return;
            }
            if (tree.IsElement(first, W, "pPr")) {
                list.Add(WordParagraph.CreateOwned(document, tree, paragraph));
                return;
            }
        } else if (tree.IsElement(first, W, "pPr") && tree.IsElement(second, W, "r")
            && tree.FindChild(second, W, "fldChar") == NoNode
            && NextElement(tree, tree.NextSiblingOf(second)) == NoNode) {
            list.Add(WordParagraph.CreateOwned(document, tree, paragraph, second));
            return;
        }

        var paragraphNode = new OfficeXmlNode(tree, paragraph);
        int fieldDepth = 0;
        List<OfficeXmlNode>? fieldRuns = null;
        List<int>? fieldRunPositions = null;
        int projectedStart = list.Count;
        foreach (OfficeXmlNode child in paragraphNode.SelectedChildren()) AppendInline(child, depth: 0);
        if (fieldRuns != null)
            WordComplexFieldRunVisibility.InsertOpenFieldResultRuns(document, paragraphNode, fieldRuns, fieldRunPositions!, list);
        // A paragraph that holds nothing but range markers, such as the end of a bookmark or the start of a move,
        // is an empty paragraph. One whose content is all tracked deletions projects no run, but views that show
        // revisions still need its handle to reach the deleted runs.
        if (list.Count == projectedStart && (DeletedRevisionParagraphsScope.Value || !HasDeletedRevisionContent(paragraphNode)))
            list.Add(WordParagraph.CreateOwned(document, tree, paragraph));

        void AppendInline(OfficeXmlNode element, int depth) {
            if (depth >= 128) throw new InvalidDataException("Word inline content exceeds the supported depth.");
            if (element.NamespaceId == OfficeXmlNamespaces.Math && element.LocalName is "oMath" or "oMathPara") {
                list.Add(WordParagraph.CreateOwnedEquation(document, tree, paragraph, element.Node));
                return;
            }
            if (element.NamespaceId != W) return;
            switch (element.LocalName) {
                case "r":
                    string? marker = element.WChild("fldChar").WAttr("fldCharType");
                    if (fieldRuns != null) {
                        fieldRuns.Add(element);
                        fieldRunPositions!.Add(list.Count);
                        if (marker == "begin") fieldDepth++;
                        else if (marker == "end" && --fieldDepth == 0) {
                            list.Add(WordParagraph.CreateOwnedField(document, paragraphNode, default, fieldRuns));
                            fieldRuns = null;
                        }
                    } else if (marker == "begin") {
                        fieldDepth = 1;
                        fieldRuns = new List<OfficeXmlNode> { element };
                        fieldRunPositions = new List<int> { list.Count };
                    } else {
                        list.Add(WordParagraph.CreateOwned(document, tree, paragraph, element.Node));
                    }
                    break;
                case "ins":
                case "moveTo":
                case "customXml":
                case "smartTag":
                case "bdo":
                case "dir":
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

    private static readonly AsyncLocal<bool> DeletedRevisionParagraphsScope = new();

    /// <summary>Whether the current scope shows deleted revisions, as a markup view does.</summary>
    internal static bool IncludesDeletedRevisions => DeletedRevisionParagraphsScope.Value;

    /// <summary>
    /// While the returned scope is open, a paragraph that holds only tracked deletions projects one
    /// paragraph handle instead of none, so a converter showing revision markup can draw it.
    /// </summary>
    internal static IDisposable IncludeDeletedRevisionParagraphs() {
        bool previous = DeletedRevisionParagraphsScope.Value;
        DeletedRevisionParagraphsScope.Value = true;
        return new DeletedRevisionParagraphsRestore(previous);
    }

    private sealed class DeletedRevisionParagraphsRestore : IDisposable {
        private readonly bool _previous;
        private bool _disposed;

        internal DeletedRevisionParagraphsRestore(bool previous) => _previous = previous;

        public void Dispose() {
            if (_disposed) return;
            _disposed = true;
            DeletedRevisionParagraphsScope.Value = _previous;
        }
    }

    /// <summary>
    /// Whether the paragraph's inline content holds a deletion, looking through the wrappers that paragraph
    /// projection enters without a handle of their own (<c>w:ins</c>, <c>w:moveTo</c>, <c>w:customXml</c>, <c>w:smartTag</c>, <c>w:bdo</c> and <c>w:dir</c>).
    /// </summary>
    private static bool HasDeletedRevisionContent(OfficeXmlNode container, int depth = 0) {
        if (depth >= 128) return false;
        foreach (OfficeXmlNode child in container.SelectedChildren()) {
            if (child.NamespaceId != W) continue;
            if (child.LocalName is "del" or "moveFrom") return true;
            if (child.LocalName is "ins" or "moveTo" or "customXml" or "smartTag" or "bdo" or "dir" && HasDeletedRevisionContent(child, depth + 1)) return true;
        }
        return false;
    }

    private static int NextElement(OfficeXmlTree tree, int node) {
        while (node != NoNode && tree.KindOf(node) != OfficeXmlTreeNodeKind.Element) node = tree.NextSiblingOf(node);
        return node;
    }

    /// <summary>
    /// Appends a paragraph to the body before its final section properties, with the shape
    /// <see cref="WordDocument.AddParagraph(string)"/> writes: <c>w:pPr</c> first, then a run with the text when there is text.
    /// </summary>
    internal static WordParagraph AddParagraph(WordDocument document, WordPackageModel model, bool withRun) {
        WordOwnedEdits.PrepareBodyEdit(model);
        var body = new OfficeXmlNode(model.Document, model.Body);
        return AddParagraph(document, model, withRun, WordDocument.GetBodyInsertionBoundary(body).Node);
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
        WordRevisionRecorder.RecordInsertedParagraph(document, new OfficeXmlNode(tree, paragraph));
        model.MarkChanged();
        WordParagraph result = WordParagraph.CreateOwned(document, tree, paragraph, run);
        result._wrapsParagraph = withRun;
        return result;
    }

}
