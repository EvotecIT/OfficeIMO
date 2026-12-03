using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordSection {
    private const int SectionNamespace = OfficeXmlNamespaces.WordprocessingML;
    private OfficeXmlNode _ownedSectionNode;

    internal OfficeXmlNode SectionNode {
        get {
            if (_ownedSectionNode.Exists) {
                if (_document._ownedModel != null) return _ownedSectionNode;
                if (_document.DisposedReadModel is { } copy) {
                    if (!ReferenceEquals(copy.Document, _ownedSectionNode.Tree)) {
                        int node = _document.DisposedCopyNode(_ownedSectionNode.Node);
                        _ownedSectionNode = new OfficeXmlNode(copy.Document, node);
                    }
                    if (_ownedSectionNode.Exists) return _ownedSectionNode;
                }
            }
            return SdkSectionNode;
        }
    }

    internal OfficeXmlNode EditSectionNode() {
        OfficeXmlNode node = SectionNode;
        if (node.Tree != null && _document._ownedModel is { } model) {
            WordOwnedEdits.PrepareBodyEdit(model);
            model.MarkChanged();
        }
        return node;
    }

    internal OfficeXmlNode EnsureSectionChild(string name) {
        OfficeXmlNode section = EditSectionNode();
        OfficeXmlNode child = FindSectionChild(section, name);
        return child.Exists ? child : AddSectionChild(section, name);
    }

    internal static OfficeXmlNode FindSectionChild(OfficeXmlNode section, string name) {
        OfficeXmlNode direct = section.Child(SectionNamespace, name);
        if (direct.Exists) return direct;
        foreach (OfficeXmlNode child in EffectiveSectionChildren(section)) {
            if (child.Is(SectionNamespace, name)) return child;
        }
        return default;
    }

    internal static OfficeXmlNode AddSectionChild(OfficeXmlNode section, string name) {
        const int W = SectionNamespace;
        const int Mc = OfficeXmlNamespaces.MarkupCompatibility;
        OfficeXmlChildOrder order = WSectPrView.Order;
        int desired = order.RankOf(W, name);

        for (OfficeXmlNode parent = section; parent.Exists;) {
            OfficeXmlNode reference = default;
            OfficeXmlNode nested = default;
            foreach (OfficeXmlNode child in parent.Children()) {
                int rank = order.RankOf(child.NamespaceId, child.LocalName);
                if (child.Is(Mc, "AlternateContent")) {
                    OfficeXmlNode branch = WordAlternateContentResolver.SelectBranch(child);
                    int first = int.MaxValue;
                    foreach (OfficeXmlNode selected in EffectiveSectionChildren(branch)) {
                        int selectedRank = order.RankOf(selected.NamespaceId, selected.LocalName);
                        if (selectedRank < 0) continue;
                        first = Math.Min(first, selectedRank);
                        rank = Math.Max(rank, selectedRank);
                    }
                    if (first <= desired && rank > desired) {
                        nested = branch;
                        break;
                    }
                }
                if (rank > desired) {
                    reference = child;
                    break;
                }
                if (rank >= 0) reference = default;
                else if (reference.IsNone) reference = child;
            }
            if (nested.IsNone) return parent.InsertBefore(section.CreateElement(W, name), reference);
            parent = nested;
        }
        throw new InvalidOperationException("Missing section properties.");
    }

    private static IEnumerable<OfficeXmlNode> EffectiveSectionChildren(OfficeXmlNode parent) {
        const int Mc = OfficeXmlNamespaces.MarkupCompatibility;
        OfficeXmlNode child = parent.FirstChild;
        while (child.Exists) {
            if (child.Is(Mc, "AlternateContent")) {
                OfficeXmlNode first = WordAlternateContentResolver.SelectBranch(child).FirstChild;
                if (first.Exists) {
                    child = first;
                    continue;
                }
            } else {
                yield return child;
            }

            while (child.Exists && child.NextSibling.IsNone && child.Parent != parent) child = child.Parent.Parent;
            child = child.NextSibling;
        }
    }

    private WordSection(WordDocument document, OfficeXmlNode section) {
        _document = document;
        _ownedSectionNode = section;
        _margins = new WordMargins(document, this);
        Borders = new WordBorders(this);
        _pageSizes = new WordPageSizes(document, this);
    }

    internal static List<WordSection> LoadOwnedSections(WordDocument document, WordPackageModel model) {
        // The SDK initializes missing final properties when it first loads the sections.
        WordOwnedSave.EnsureBodySectionProperties(model);
        var sections = new List<WordSection>();
        OfficeXmlNode body = new OfficeXmlNode(model.Document, model.Body);
        foreach (OfficeXmlNode paragraph in body.Children(SectionNamespace, "p")) {
            OfficeXmlNode section = paragraph.Child(SectionNamespace, "pPr").Child(SectionNamespace, "sectPr");
            if (section.Exists) sections.Add(new WordSection(document, section));
        }
        sections.Add(new WordSection(document, body.Child(SectionNamespace, "sectPr")));
        model.ParagraphsHandedOut = true;
        return sections;
    }

    internal static WordSection AddOwnedSection(WordDocument document, WordPackageModel model, string breakToken) {
        List<WordSection> sections = document.Sections;
        if (sections.Count == 0) {
            // Removing the last section leaves the body without section properties; the new section becomes them.
            WordOwnedSave.EnsureBodySectionProperties(model);
            var only = new WordSection(document, new OfficeXmlNode(model.Document, model.Body).Child(SectionNamespace, "sectPr"));
            sections.Add(only);
            only.SetBreakType(breakToken);
            return only;
        }
        WordSection preceding = sections[sections.Count - 1];
        OfficeXmlNode final = preceding.EditSectionNode();
        OfficeXmlNode body = new OfficeXmlNode(model.Document, model.Body);
        PlaceFinalSection(body, final);
        OfficeXmlNode paragraph = body.CreateElement(SectionNamespace, "p");
        OfficeXmlNode properties = paragraph.Append(paragraph.CreateElement(SectionNamespace, "pPr"));
        OfficeXmlNode boundary = properties.Append(properties.CreateElement(SectionNamespace, "sectPr"));
        boundary.SetAttribute(SectionNamespace, "rsidR", WordHeadersAndFooters.GenerateRsid());
        CopySectionProperties(final, boundary);
        body.InsertBefore(paragraph, final);

        preceding._ownedSectionNode = boundary;
        var section = new WordSection(document, final);
        sections.Add(section);
        section.SetBreakType(breakToken);
        OfficeXmlNode pageNumbers = FindSectionChild(final, "pgNumType");
        if (pageNumbers.Exists) pageNumbers.SetAttribute(SectionNamespace, "start", null);
        return section;
    }

    private WordParagraph? AddOwnedSectionParagraph(bool newRun) {
        if (_document._ownedModel is not { } model || _ownedSectionNode.IsNone) return null;
        OfficeXmlNode body = new OfficeXmlNode(model.Document, model.Body);
        OfficeXmlNode boundary = FindOwnedBodyBoundary(body);
        if (boundary.IsNone) return null;
        if (boundary.Is(SectionNamespace, "sectPr")) PlaceFinalSection(body, boundary);
        WordParagraph result = WordOwnedParagraphs.AddParagraph(_document, model, newRun, boundary.Node);
        result.Parent = this;
        return result;
    }

    private static void PlaceFinalSection(OfficeXmlNode body, OfficeXmlNode final) {
        WordDocument.PlaceClosingSection(body, final, WordTableXml.TerminalExtension(body));
    }

    private bool TryReadOwnedSectionParagraphs(out List<WordParagraph> paragraphs) {
        paragraphs = null!;
        if (_ownedSectionNode.IsNone) return false;
        WordPackageModel? model = _document._ownedModel ?? _document.DisposedReadModel;
        if (model == null) return false;
        List<WordSection> sections = _document.Sections;
        int ordinal = sections.IndexOf(this);
        if (ordinal < 0) return false;
        OfficeXmlNode body = new OfficeXmlNode(model.Document, model.Body);
        OfficeXmlNode first = body.FirstChild;
        if (ordinal > 0) {
            OfficeXmlNode preceding = sections[ordinal - 1].FindOwnedBodyBoundary(body);
            if (!preceding.Is(SectionNamespace, "p")) return false;
            first = preceding.NextSibling;
        }

        OfficeXmlNode stop = default;
        if (ordinal < sections.Count - 1) {
            OfficeXmlNode boundary = FindOwnedBodyBoundary(body);
            if (!boundary.Is(SectionNamespace, "p")) return false;
            stop = boundary.NextSibling;
        }
        paragraphs = WordOwnedParagraphs.CollectRegion(_document, model.Document, first.Node, stop.Node);
        return true;
    }

    private OfficeXmlNode FindOwnedBodyBoundary(OfficeXmlNode body) {
        OfficeXmlNode section = SectionNode;
        if (section.Parent == body) return section;
        OfficeXmlNode paragraph = section.Parent.Parent;
        return paragraph.Parent == body && paragraph.Is(SectionNamespace, "p") ? paragraph : default;
    }

    private WordSection? CloneOwnedSection() {
        if (_document._ownedModel is not { } model || _ownedSectionNode.IsNone) return null;
        const int W = SectionNamespace;
        OfficeXmlNode body = new OfficeXmlNode(model.Document, model.Body);
        OfficeXmlNode boundary = FindOwnedBodyBoundary(body);
        bool final = boundary.Is(W, "sectPr");
        if (!final && !boundary.Is(W, "p")) return null;

        List<WordSection> sections = _document.Sections;
        int ordinal = sections.IndexOf(this);
        if (ordinal < 0) return null;
        OfficeXmlNode preceding = ordinal == 0 ? default : sections[ordinal - 1].FindOwnedBodyBoundary(body);
        if (ordinal > 0 && !preceding.Is(W, "p")) return null;

        OfficeXmlNode first = preceding.Exists ? preceding.NextSibling : body.FirstChild;
        if (final) {
            // The final section's properties sit under the body: this section now ends at a boundary paragraph that
            // carries a copy of them, and the copied content becomes the final section.
            PlaceFinalSection(body, boundary);
            OfficeXmlNode terminal = WordTableXml.TerminalExtension(body);
            OfficeXmlNode end = terminal.Exists ? terminal : boundary;
            var content = new List<OfficeXmlNode>();
            for (OfficeXmlNode current = first; current.Exists && current != end; current = current.NextSibling) content.Add(current);
            OfficeXmlNode paragraph = body.CreateElement(W, "p");
            OfficeXmlNode properties = paragraph.Append(paragraph.CreateElement(W, "pPr"));
            OfficeXmlNode ending = properties.Append(properties.CreateElement(W, "sectPr"));
            CopySectionProperties(boundary, ending);
            body.InsertBefore(paragraph, end);
            foreach (OfficeXmlNode current in content) CloneBlock(current, end);
            _ownedSectionNode = ending;
            var last = new WordSection(_document, boundary);
            sections.Insert(ordinal + 1, last);
            model.MarkChanged();
            return last;
        }

        OfficeXmlNode reference = boundary.NextSibling;
        for (OfficeXmlNode current = first; current.Exists && current != boundary; current = current.NextSibling)
            CloneBlock(current, reference);
        OfficeXmlNode copy = body.InsertBefore(boundary.Clone(), reference);

        var section = new WordSection(_document, copy.Child(W, "pPr").Child(W, "sectPr"));
        sections.Insert(ordinal + 1, section);
        model.MarkChanged();
        return section;
    }

    private static void CloneBlock(OfficeXmlNode block, OfficeXmlNode reference) {
        OfficeXmlNode copy = block.Clone();
        WordTable.CopyGridNormalizationState(block, copy);
        block.Parent.InsertBefore(copy, reference);
    }

    private bool TryRemovePlainOwnedSection() {
        if (_document._ownedModel is not { } model || _ownedSectionNode.IsNone) return false;
        const int W = SectionNamespace;
        OfficeXmlNode body = new OfficeXmlNode(model.Document, model.Body);
        OfficeXmlNode boundary = FindOwnedBodyBoundary(body);
        if (boundary.IsNone || HasRunningStoryParts(_ownedSectionNode)) return false;

        List<WordSection> sections = _document.Sections;
        int ordinal = sections.IndexOf(this);
        if (ordinal < 0 || sections.Count == 1) return false;
        OfficeXmlNode previous = ordinal == 0 ? default : sections[ordinal - 1].FindOwnedBodyBoundary(body);
        if (ordinal > 0 && !previous.Is(W, "p")) return false;
        OfficeXmlNode first = previous.Exists ? previous.NextSibling : body.FirstChild;
        for (OfficeXmlNode node = first; node.Exists && node != boundary; node = node.NextSibling) {
            if (!IsPlainOwnedBodyParagraph(node)) return false;
        }
        bool keepBoundaryParagraph = false;
        if (boundary.Is(W, "p")) {
            if (!IsPlainOwnedBodyParagraph(boundary)) return false;
            OfficeXmlNode properties = boundary.Child(W, "pPr");
            keepBoundaryParagraph = boundary.FirstChild == properties && properties.NextSibling.IsNone &&
                properties.FirstChild == _ownedSectionNode && _ownedSectionNode.NextSibling.IsNone;
        }

        for (OfficeXmlNode node = first; node.Exists && node != boundary;) {
            OfficeXmlNode next = node.NextSibling;
            node.Remove();
            node = next;
        }
        if (keepBoundaryParagraph) _ownedSectionNode.Remove();
        else boundary.Remove();
        sections.RemoveAt(ordinal);
        model.MarkChanged();
        return true;
    }

    private static bool HasRunningStoryParts(OfficeXmlNode section) {
        foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(section)) {
            if (node.Is(SectionNamespace, "headerReference") || node.Is(SectionNamespace, "footerReference")) return true;
        }
        return false;
    }

    private static bool IsPlainOwnedBodyParagraph(OfficeXmlNode paragraph) {
        const int W = SectionNamespace;
        if (!paragraph.Is(W, "p")) return false;
        foreach (OfficeXmlNode child in paragraph.Children()) {
            if (child.Is(W, "pPr")) {
                if (child.Child(W, "numPr").Exists) return false;
                continue;
            }
            if (!child.Is(W, "r")) return false;
            foreach (OfficeXmlNode runChild in child.Children()) {
                if (!(runChild.Is(W, "rPr") || runChild.Is(W, "t"))) return false;
            }
        }
        return true;
    }

    private void EnsureSdkSection() {
        if (_ownedSectionNode.IsNone) return;
        if (_document.IsDisposed) _document.OpenSdkPackageAfterDispose();
        else _document.OpenSdkPackage(null);
    }
}

public partial class WordDocument {
    private List<WordSection>? _ownedSections;

    /// <summary>Makes the sections read their header and footer references again after the body markup changed directly.</summary>
    internal void InvalidateOwnedRunningStories() {
        if (_ownedSections == null) return;
        foreach (WordSection section in _ownedSections) section.InvalidateOwnedStories();
    }

    private void BindOwnedSections() {
        List<WordSection>? owned = _ownedSections;
        if (owned == null || _ownedNodeElements is not { } nodes) return;
        _ownedSections = null;
        if (owned.Count != _sections.Count) return;

        bool allBound = true;
        for (int index = 0; index < _sections.Count; index++) {
            WordSection section = owned[index];
            section.BindSdkSection(_sections[index], nodes);
            if (section.HasSdkSection) _sections[index] = section;
            else allBound = false;
        }
        // Preserve the collection already returned to the caller when the sections correspond.
        if (allBound) _sections = owned;
    }
}
