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

        OfficeXmlNode copy = OccurrenceNode.Clone();
        OfficeXmlNode run = target.CreateElement(WordXml.W, "r");
        if (!ImageVmlNode.IsNone) {
            OfficeXmlNode picture = Add(run, WordXml.W, "pict");
            copy.SetAttribute("id", "image-" + Guid.NewGuid().ToString("N"));
            string? reference = copy.Attribute("type");
            if (reference?.StartsWith("#", StringComparison.Ordinal) == true) {
                string definitionId = reference.Substring(1);
                OfficeXmlNode definition = WordFieldInventory.EnumerateFieldContent(source.Root).FirstOrDefault(
                    element => element.Is(WordXml.V, "shapetype") && element.Attribute("id") == definitionId);
                if (!definition.IsNone) {
                    OfficeXmlNode shapeType = definition.Clone();
                    string id = "image-type-" + Guid.NewGuid().ToString("N");
                    shapeType.SetAttribute("id", id);
                    copy.SetAttribute("type", "#" + id);
                    RemapRelationships(shapeType);
                    picture.Append(shapeType);
                }
            }
            RemapRelationships(copy);
            copy = picture.Append(copy);
        } else {
            RemapRelationships(copy);
            WordDrawingIdAllocator.Reassign(paragraph._document, copy);
            copy = run.Append(copy);
        }
        OfficeXmlNode attached = WordParagraph.InsertBeforeTerminalExtension(target, run);
        if (attached != run) {
            copy = ImageVmlNode.IsNone ? attached.WChild("drawing") : attached.WChild("pict").Child(WordXml.V, "shape");
        }
        paragraph.MarkInlineEdit(target);
        return new WordImage(WordParagraph.Wrap(paragraph._document, target, attached), copy);

        void RemapRelationships(OfficeXmlNode element) {
            // A copied drawing retains its extension payloads, so their package references also stay valid.
            foreach (OfficeXmlNode node in element.DescendantElements().Prepend(element)) {
                foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                    if (attribute.NamespaceUri == relationshipNamespace && attribute.Value.Length != 0)
                        node.SetAttribute(WordXml.R, attribute.LocalName, Remap(attribute.Value));
                }
            }
        }

        string Remap(string id) {
            if (ReferenceEquals(_document, paragraph._document) && string.Equals(source.PartName, destination.PartName, StringComparison.OrdinalIgnoreCase))
                return id;
            if (relationships.TryGetValue(id, out string? existing)) return existing;
            WordPartRelationship reference = source.Relationships.FirstOrDefault(relationship => relationship.Id == id);
            string mapped;
            if (reference.Type == WordPackageView.HyperlinkRelationshipType && reference.Target != null) {
                mapped = destination.AddHyperlinkRelationship(reference.Target, reference.IsExternal);
            } else if (reference.IsExternal && reference.Target != null) {
                mapped = destination.AddExternalRelationship(reference.Type, reference.Target);
            } else if (source.GetPartById(id) is { } part && part.ContentType is string contentType) {
                mapped = destination.CopyImagePart(part, contentType);
            } else {
                throw new InvalidOperationException("The source drawing relationship cannot be resolved.");
            }
            relationships.Add(id, mapped);
            return mapped;
        }
    }
}
