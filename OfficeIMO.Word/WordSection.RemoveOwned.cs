using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordSection {
    private const string WordprocessingContentTypePrefix = "application/vnd.openxmlformats-officedocument.wordprocessingml.";

    /// <summary>
    /// Removes the section on OfficeIMO's own package: its content, the running stories only it references and the list
    /// definitions nothing else uses any more.
    /// </summary>
    private bool TryRemoveOwnedSection() {
        if (_document._ownedModel is not { } model || _ownedSectionNode.IsNone || _document.IsOwnedReadOnly ||
            _document.Sections.Count == 0) return false;
        HashSet<int> numberingIds = CollectOwnedNumberingIds(model);

        foreach (WordElement element in ElementsByType.ToList()) {
            switch (element) {
                case WordParagraph paragraph: paragraph.Remove(); break;
                case WordTable table: table.Remove(); break;
                case WordTextBox textBox: textBox.Remove(); break;
                case WordImage image: image.Remove(); break;
                case WordEmbeddedDocument embedded: embedded.Remove(); break;
            }
        }

        const int W = SectionNamespace;
        const int R = OfficeXmlNamespaces.Relationships;
        OfficeXmlNode section = EditSectionNode();
        foreach (OfficeXmlNode reference in section.Children().ToList()) {
            bool header = reference.Is(W, "headerReference");
            if (!header && !reference.Is(W, "footerReference")) continue;
            string? id = reference.Attribute(R, "id");
            if (id != null && !IsStoryReferencedElsewhere(reference.LocalName, id)) RemoveOwnedStoryPart(model, id);
            reference.Remove();
        }

        if (section.Parent.Exists) section.Remove();

        _document.Sections.Remove(this);
        RemoveOwnedOrphanedNumbering(model, numberingIds);
        model.MarkChanged();
        return true;
    }

    private bool IsStoryReferencedElsewhere(string referenceName, string id) {
        foreach (WordSection other in _document.Sections) {
            if (ReferenceEquals(other, this)) continue;
            foreach (OfficeXmlNode reference in other.SectionNode.Children(SectionNamespace, referenceName)) {
                if (reference.Attribute(OfficeXmlNamespaces.Relationships, "id") == id) return true;
            }
        }
        return false;
    }

    private void RemoveOwnedStoryPart(WordPackageModel model, string id) {
        string? part = model.Package.GetRelationshipTarget(model.MainPartName, id);
        if (part == null || !model.Package.PartExists(part)) return;
        _document.RetireOwnedStoryParts(part);
        WordPartView.RemoveOwnedPartRelationships(model.Package, model.MainPartName, link => link.Attribute("Id") == id);
    }

    private static HashSet<int> CollectOwnedNumberingIds(WordPackageModel model) {
        var numberingIds = new HashSet<int>();
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var pending = new Stack<string>();
        pending.Push(model.MainPartName);
        while (pending.Count > 0) {
            string part = pending.Pop();
            if (!visited.Add(part) || !model.Package.PartExists(part)) continue;
            // An embedded Word package shares the prefix but is a ZIP; every WordprocessingML XML part ends in +xml.
            // The main part is always markup, including the macro-enabled main parts whose type has another prefix.
            if (string.Equals(part, model.MainPartName, StringComparison.OrdinalIgnoreCase) ||
                model.Package.GetContentType(part) is { } contentType &&
                contentType.StartsWith(WordprocessingContentTypePrefix, StringComparison.OrdinalIgnoreCase) &&
                contentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase)) {
                OfficeXmlTree tree = model.Package.GetXml(part);
                foreach (OfficeXmlNode node in WordXmlNodes.Descendants(new OfficeXmlNode(tree, tree.Root))) {
                    if (node.Is(SectionNamespace, "numId") && int.TryParse(node.Attribute(SectionNamespace, "val"),
                        System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int value)) {
                        numberingIds.Add(value);
                    }
                }
            }

            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(part);
            if (!model.Package.PartExists(relationshipsPart)) continue;
            OfficeXmlTree relationships = model.Package.GetRelationships(part);
            foreach (OfficeXmlNode link in new OfficeXmlNode(relationships, relationships.Root)
                         .Children(OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (link.Attribute("Id") is { } linkId && model.Package.GetRelationshipTarget(part, linkId) is { } target) pending.Push(target);
            }
        }
        return numberingIds;
    }

    private void RemoveOwnedOrphanedNumbering(WordPackageModel model, HashSet<int> numberingIds) {
        string? numberingPart = WordOwnedSave.RelatedParts(model, WordPackageView.NumberingRelationshipType).FirstOrDefault();
        if (numberingPart == null || !model.Package.PartExists(numberingPart)) return;
        const int W = SectionNamespace;
        OfficeXmlTree tree = model.Package.GetXml(numberingPart);
        OfficeXmlNode numbering = new(tree, tree.Root);
        HashSet<int> referenced = CollectOwnedNumberingIds(model);

        foreach (int numberingId in numberingIds) {
            if (referenced.Contains(numberingId)) continue;
            OfficeXmlNode instance = default;
            foreach (OfficeXmlNode candidate in numbering.Children(W, "num")) {
                if (ParseInt(candidate.Attribute(W, "numId")) == numberingId) { instance = candidate; break; }
            }
            if (instance.IsNone) continue;
            int? abstractId = ParseInt(instance.Child(W, "abstractNumId").Attribute(W, "val"));
            instance.Remove();
            if (abstractId is not int value || FindNumberingChild(numbering, "num", candidate =>
                    ParseInt(candidate.Child(W, "abstractNumId").Attribute(W, "val")) == value).Exists) continue;
            FindNumberingChild(numbering, "abstractNum", candidate => ParseInt(candidate.Attribute(W, "abstractNumId")) == value).Remove();
        }

        if (numbering.Child(W, "abstractNum").IsNone && numbering.Child(W, "num").IsNone && numbering.Child(W, "numPicBullet").IsNone) {
            _document.RemoveNumberingPart();
        }

        static OfficeXmlNode FindNumberingChild(OfficeXmlNode numbering, string name, Func<OfficeXmlNode, bool> match) {
            foreach (OfficeXmlNode candidate in numbering.Children(W, name)) {
                if (match(candidate)) return candidate;
            }
            return default;
        }

        static int? ParseInt(string? value) =>
            int.TryParse(value, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int parsed)
                ? parsed : null;
    }
}

public partial class WordDocument {
    internal void RetireOwnedStoryParts(string partName) =>
        RetireOwnedRunningStories(new HashSet<string>(StringComparer.OrdinalIgnoreCase) { partName });
}
