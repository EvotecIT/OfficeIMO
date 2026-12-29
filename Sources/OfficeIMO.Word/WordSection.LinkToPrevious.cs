using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordSection {
    /// <summary>Whether the section shows the previous section's header or footer of a type, having none of its own.</summary>
    internal bool IsLinkedToPrevious(bool header, OfficeHeaderFooterKind type) =>
        GetSectionOrdinal() > 0 && !HasRunningStoryReference(header ? "headerReference" : "footerReference", type);

    /// <summary>
    /// Links the section's header or footer of a type to the previous section's, removing the section's own story, or
    /// unlinks it, giving the section its own copy of the story it showed until now.
    /// </summary>
    internal void SetLinkedToPrevious(bool header, OfficeHeaderFooterKind type, bool linked) {
        if (_document._ownedModel is not { } model) throw new ObjectDisposedException(nameof(WordDocument));
        if (_document.IsOwnedReadOnly) throw new InvalidOperationException("The document was opened read-only.");
        if (GetSectionOrdinal() == 0) {
            if (!linked) return;
            throw new InvalidOperationException("The first section has no previous section to link to.");
        }
        if (IsLinkedToPrevious(header, type) == linked) return;
        string token = RunningStoryTypeToken(type);
        if (linked) {
            Unreference(model, header, token);
            return;
        }

        WordHeaderFooter? shown = header ? _document.Sections[GetSectionOrdinal() - 1].ResolveHeader(type)
            : _document.Sections[GetSectionOrdinal() - 1].ResolveFooter(type);
        string? source = shown?.StoryPartName;
        if (source == null || !model.Package.PartExists(source)) {
            TryAddOwnedStory(header, token);
            return;
        }
        AddStoryCopy(model, header, token, source);
    }

    /// <summary>Whether another section refers to the same header or footer part as this section does for a type of page.</summary>
    internal bool SharesStoryWithAnotherSection(bool header, OfficeHeaderFooterKind type) =>
        StoryPartOf(header, type) is { } part && _document.Sections.Any(section => section != this && section.CountStoryReferences(header, part) > 0);

    /// <summary>
    /// Gives the section its own copy of a header or footer part that another section, or another type of page, refers to as
    /// well. Returns whether the part was shared.
    /// </summary>
    internal bool SeparateSharedStory(bool header, OfficeHeaderFooterKind type) {
        if (_document._ownedModel is not { } model || StoryPartOf(header, type) is not { } source || !model.Package.PartExists(source)) return false;
        if (_document.Sections.Sum(section => section.CountStoryReferences(header, source)) < 2) return false;
        string token = RunningStoryTypeToken(type);
        Unreference(model, header, token);
        AddStoryCopy(model, header, token, source);
        return true;
    }

    private string? StoryPartOf(bool header, OfficeHeaderFooterKind type) => StoryPartOf(FindChild(SectionNode, WStory,
        header ? "headerReference" : "footerReference", node => (node.Attribute(WStory, "type") ?? "default") == RunningStoryTypeToken(type)));

    private string? StoryPartOf(OfficeXmlNode reference) =>
        reference.Attribute(OfficeXmlNamespaces.Relationships, "id") is { } id && _document._ownedModel is { } model
            ? model.Package.GetRelationshipTarget(model.MainPartName, id) : null;

    private int CountStoryReferences(bool header, string part) => SectionNode.Elements(WStory, header ? "headerReference" : "footerReference")
        .Count(node => string.Equals(StoryPartOf(node), part, StringComparison.OrdinalIgnoreCase));

    private void AddStoryCopy(WordPackageModel model, bool header, string token, string source) {
        // Identifiers in use are read before the copy exists, so its bookmarks and paragraphs get their own.
        var identifiers = new WordDocumentMerge.DestinationIdentifiers(WordPackageView.For(_document).Main!);
        string name = header ? "header" : "footer";
        string copy = model.Package.NumberedPartName("/word/" + name, ".xml");
        model.Package.CreateBinaryPart(copy, model.Package.GetContentType(source), model.Package.ReadPartBytes(source));
        // The copy keeps the relationship ids its markup refers to; both parts sit in the same folder. Pictures stay
        // shared, while a chart gets its own part and workbook so editing one section's chart leaves the other's alone.
        WordPackagePartCopier? copier = null;
        foreach (OfficeOpcRelationship relationship in model.Package.ReadRelationships(source)) {
            string? target = relationship.IsExternal || relationship.TargetPartName == null ? null
                : model.Package.GetPartName(relationship.TargetPartName);
            if (target != null && WordPackagePartCopier.IsCopiedWithContent(relationship.Type)) {
                copier ??= new WordPackagePartCopier(model.Package, model.Package);
                model.Package.AddRelationship(copy, relationship.Type, WordPackagePartCopier.RelationshipTarget(copy, copier.Copy(target)),
                    id: relationship.Id);
            } else {
                model.Package.AddRelationship(copy, relationship.Type, relationship.Target, relationship.IsExternal, relationship.Id);
            }
        }
        // Drawing, content control, bookmark and paragraph identifiers are unique across the document, so the copy gets its own.
        OfficeXmlTree story = model.Package.GetXml(copy);
        OfficeXmlNode storyRoot = new(story, story.Root);
        WordDocumentMerge.RemapBookmarks(new[] { storyRoot }, identifiers);
        WordDocumentMerge.RemapParagraphIds(new[] { storyRoot }, identifiers);
        WordDrawingIdAllocator.Reassign(_document, storyRoot);
        _document.AssignNewSdtIds(storyRoot);
        // The remapped identifiers bypass the document's counters, so the next allocation scans again.
        _document.InvalidateIdentifierState();
        ReadOwnedStories(model);
        AddOwnedStoryReference(model, header, token, copy);
    }

    private void Unreference(WordPackageModel model, bool header, string token) {
        const int R = OfficeXmlNamespaces.Relationships;
        string referenceName = header ? "headerReference" : "footerReference";
        OfficeXmlNode section = EditSectionNode();
        OfficeXmlNode reference = FindChild(section, WStory, referenceName, node => (node.Attribute(WStory, "type") ?? "default") == token);
        if (reference.IsNone) return;
        string? id = reference.Attribute(R, "id");
        reference.Remove();
        ForgetOwnedStory(header, token);
        model.MarkChanged();
        if (id == null) return;

        // Another section may show the same part through the same relationship.
        OfficeXmlNode body = new(model.Document, model.Body);
        foreach (OfficeXmlNode node in WordXmlNodes.Descendants(body)) {
            if (node.Attribute(R, "id") == id) return;
        }
        string? part = model.Package.GetRelationshipTarget(model.MainPartName, id);
        OfficeXmlTree links = model.Package.GetRelationships(model.MainPartName);
        OfficeXmlNode link = FindChild(new OfficeXmlNode(links, links.Root), OfficeXmlNamespaces.PackageRelationships, "Relationship",
            node => node.Attribute("Id") == id);
        if (link.Exists) link.Remove();
        if (part == null || !model.Package.PartExists(part)) return;
        foreach (string linksPart in model.Package.PartNames.ToList()) {
            if (OfficeOpcPartNames.GetRelationshipSourceDirectory(linksPart) == null) continue;
            foreach (OfficeOpcRelationship relationship in model.Package.ReadRelationships(SourceOf(linksPart))) {
                if (!relationship.IsExternal && string.Equals(relationship.TargetPartName, part, StringComparison.OrdinalIgnoreCase)) return;
            }
        }
        _document.RetireOwnedStoryParts(part);
        string storyLinks = OfficeOpcPartNames.GetRelationshipsPartName(part);
        model.Package.DeletePart(part);
        if (model.Package.PartExists(storyLinks)) model.Package.DeletePart(storyLinks);

        static string? SourceOf(string linksPart) {
            // "/word/_rels/document.xml.rels" belongs to "/word/document.xml"; "/_rels/.rels" to the package.
            int folder = linksPart.LastIndexOf("/_rels/", StringComparison.Ordinal);
            string file = linksPart.Substring(folder + "/_rels/".Length);
            if (file == ".rels") return null;
            return linksPart.Substring(0, folder + 1) + file.Substring(0, file.Length - ".rels".Length);
        }
    }

    private static OfficeXmlNode FindChild(OfficeXmlNode parent, int namespaceId, string localName, Func<OfficeXmlNode, bool> match) {
        foreach (OfficeXmlNode child in parent.Children(namespaceId, localName)) {
            if (match(child)) return child;
        }
        return default;
    }
}
