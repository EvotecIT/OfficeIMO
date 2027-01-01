using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordImage {
    private WordImage CloneToParagraph(WordParagraph paragraph) {
        WordPartView source = GetContainingPart()
            ?? throw new InvalidOperationException("The source drawing relationship owner is missing.");
        OfficeXmlNode target = paragraph.ParagraphNode;
        WordPartView destination = WordPackageView.PartContaining(paragraph._document, target)
            ?? throw new InvalidOperationException("The destination drawing relationship owner is missing.");
        string relationshipNamespace = OfficeXmlNamespaces.KnownUri(WordXml.R)!;
        var relationships = new Dictionary<string, string>(StringComparer.Ordinal);

        OfficeXmlNode copy = OccurrenceNode.Clone(preserveMarkup: true);
        OfficeXmlNode run = target.CreateElement(WordXml.W, "r");
        OfficeXmlNode shapeType = default;
        if (!ImageVmlNode.IsNone) {
            OfficeXmlNode picture = Add(run, WordXml.W, "pict");
            copy.SetAttribute("id", "image-" + Guid.NewGuid().ToString("N"));
            string? reference = copy.Attribute("type");
            if (reference?.StartsWith("#", StringComparison.Ordinal) == true) {
                string definitionId = reference.Substring(1);
                OfficeXmlNode definition = WordFieldInventory.EnumerateFieldContent(source.Root).FirstOrDefault(
                    element => element.Is(WordXml.V, "shapetype") && element.Attribute("id") == definitionId);
                if (!definition.IsNone) {
                    shapeType = definition.Clone(preserveMarkup: true);
                    string id = "image-type-" + Guid.NewGuid().ToString("N");
                    shapeType.SetAttribute("id", id);
                    copy.SetAttribute("type", "#" + id);
                }
            }
            RemapRelationships(copy, shapeType);
            if (!shapeType.IsNone) AppendClone(picture, shapeType);
            copy = AppendClone(picture, copy);
        } else {
            RemapRelationships(copy, shapeType);
            WordDrawingIdAllocator.Reassign(paragraph._document, copy);
            copy = AppendClone(run, copy);
        }
        OfficeXmlNode attached = WordParagraph.InsertBeforeTerminalExtension(target, run);
        if (attached != run) {
            copy = ImageVmlNode.IsNone ? attached.WChild("drawing") : attached.WChild("pict").Child(WordXml.V, "shape");
        }
        // A picture on a drawing canvas is copied with the charts beside it; another document already got its own parts.
        if (ReferenceEquals(_document, paragraph._document)) WordContentParts.CopyParts(attached);
        paragraph.MarkInlineEdit(target);
        return new WordImage(WordParagraph.Wrap(paragraph._document, target, attached), copy);

        static OfficeXmlNode AppendClone(OfficeXmlNode parent, OfficeXmlNode child) {
            if (ReferenceEquals(parent.Tree, child.Tree)) return parent.Append(child);
            byte[] markup = child.OuterXmlPreservingMarkup();
            var namespaces = parent.Tree?.Namespaces ?? new OfficeXmlNamespaces.Table();
            OfficeXmlTree fragment = OfficeXmlTree.Parse(markup, markup.Length, namespaces);
            return parent.InsertFragment(fragment, default, parent.LastChild);
        }

        void RemapRelationships(OfficeXmlNode element, OfficeXmlNode vmlDefinition) {
            if (ReferenceEquals(_document, paragraph._document) &&
                string.Equals(source.PartName, destination.PartName, StringComparison.OrdinalIgnoreCase)) return;

            // Includes extension references and shared VML shape definitions. Validate all dependencies before copying any parts.
            var references = new Dictionary<string, WordPartRelationship>(StringComparer.Ordinal);
            var attributes = new List<(OfficeXmlNode Node, OfficeXmlAttribute Attribute)>();
            Collect(element);
            if (!vmlDefinition.IsNone) Collect(vmlDefinition);
            foreach (var (node, attribute) in attributes) {
                node.SetAttribute(WordXml.R, attribute.LocalName, Remap(attribute.Value, references[attribute.Value]));
            }

            void Collect(OfficeXmlNode root) {
                foreach (OfficeXmlNode node in root.DescendantElements().Prepend(root)) {
                    foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                        if (attribute.NamespaceUri != relationshipNamespace || attribute.Value.Length == 0) continue;
                        attributes.Add((node, attribute));
                        if (references.ContainsKey(attribute.Value)) continue;
                        WordPartRelationship reference = source.Relationships.FirstOrDefault(relationship => relationship.Id == attribute.Value);
                        if (reference.Target == null)
                            throw new InvalidOperationException("The source drawing relationship cannot be resolved.");
                        if (!reference.IsExternal && reference.Type != WordPackageView.HyperlinkRelationshipType &&
                            (reference.Type != WordPackageView.ImageRelationshipType || source.GetPartById(attribute.Value)?.ContentType == null)) {
                            throw new InvalidOperationException("Only image parts and links can be copied with a picture.");
                        }
                        references.Add(attribute.Value, reference);
                    }
                }
            }
        }

        string Remap(string id, WordPartRelationship reference) {
            if (relationships.TryGetValue(id, out string? existing)) return existing;
            string mapped;
            if (reference.Type == WordPackageView.HyperlinkRelationshipType && reference.Target != null) {
                mapped = destination.AddHyperlinkRelationship(reference.Target, reference.IsExternal);
            } else if (reference.IsExternal && reference.Target != null) {
                mapped = destination.AddExternalRelationship(reference.Type, reference.Target);
            } else if (reference.Type == WordPackageView.ImageRelationshipType &&
                source.GetPartById(id) is { } part && part.ContentType is string contentType) {
                mapped = destination.CopyImagePart(part, contentType);
            } else {
                throw new InvalidOperationException("The source drawing relationship cannot be resolved.");
            }
            relationships.Add(id, mapped);
            return mapped;
        }
    }
}
