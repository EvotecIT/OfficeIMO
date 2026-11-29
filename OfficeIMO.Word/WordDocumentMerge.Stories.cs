using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

internal sealed partial class WordDocumentMerge {
    private const string CommentsExtendedRelationship = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";

    private List<OfficeXmlNode> ImportNotes(OfficeXmlNode staging) {
        var imported = new List<OfficeXmlNode>();
        ImportNoteStory(staging, "footnote", WordPackageView.FootnotesRelationshipType, imported);
        ImportNoteStory(staging, "endnote", WordPackageView.EndnotesRelationshipType, imported);
        return imported;
    }

    private void ImportNoteStory(OfficeXmlNode staging, string name, string relationship, List<OfficeXmlNode> imported) {
        if (_sourceView.FirstPart(relationship) is not { } sourcePart || sourcePart.Root.IsNone) return;
        var references = EnumerateImportedReferences(staging)
            .Where(node => node.Is(W, name + "Reference")).ToArray();
        if (references.Length == 0) return;

        WordPartView destinationPart = EnsureDestinationStory(relationship);
        OfficeXmlNode notes = destinationPart.Root;
        long nextId = Math.Max(1L, checked(notes.WElements(name).Select(node => ReadId(node) ?? 0L).DefaultIfEmpty(0L).Max() + 1L));
        var sourceNotes = new Dictionary<long, OfficeXmlNode>();
        foreach (OfficeXmlNode source in sourcePart.Root.Children(W, name)) {
            if (ReadId(source) is long id && !sourceNotes.ContainsKey(id)) sourceNotes.Add(id, source);
        }

        var ids = new Dictionary<long, string>();
        foreach (OfficeXmlNode reference in references) {
            if (ReadId(reference) is not long oldId) continue;
            if (!ids.TryGetValue(oldId, out string? newId)) {
                if (!sourceNotes.TryGetValue(oldId, out OfficeXmlNode source)) continue;
                newId = nextId.ToString(CultureInfo.InvariantCulture);
                nextId = checked(nextId + 1);
                OfficeXmlNode copy = InsertStoryCopy(notes, source, sourcePart, destinationPart, newId);
                imported.Add(copy);
                ids.Add(oldId, newId);
            }
            reference.SetAttribute(W, "id", newId);
        }
    }

    private static long? ReadId(OfficeXmlNode node) =>
        long.TryParse(node.WAttr("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long value) ? value : null;

    private OfficeXmlNode InsertStoryCopy(OfficeXmlNode destination, OfficeXmlNode source,
        WordPartView sourcePart, WordPartView destinationPart, string id) {
        OfficeXmlNode clone = source.Clone();
        clone.SetAttribute(W, "id", id);
        RemapStoryRelationships(clone, sourcePart, destinationPart);
        OfficeXmlNode attached = destination.InsertBefore(clone, WordTableXml.TerminalExtension(destination));
        WordPackageView.CopyGridNormalizationState(source, attached);
        return attached;
    }

    private List<OfficeXmlNode> ImportComments(IEnumerable<OfficeXmlNode> roots) {
        var imported = new List<OfficeXmlNode>();
        if (_sourceView.FirstPart(WordPackageView.CommentsRelationshipType) is not { } sourcePart || sourcePart.Root.IsNone) return imported;

        OfficeXmlNode[] anchors = roots.SelectMany(root => EnumerateImportedReferences(root))
            .Where(node => node.NamespaceId == W && node.LocalName is "commentRangeStart" or "commentRangeEnd" or "commentReference")
            .ToArray();
        if (anchors.Length == 0) return imported;

        WordPartView destinationPart = EnsureDestinationStory(WordPackageView.CommentsRelationshipType);
        OfficeXmlNode destination = destinationPart.Root;
        int next = checked(destination.WElements("comment").Select(node => node.WInt32("id") ?? 0).DefaultIfEmpty(0).Max() + 1);

        var sourceComments = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
        foreach (OfficeXmlNode comment in sourcePart.Root.Children(W, "comment")) {
            if (comment.WAttr("id") is string id && !sourceComments.ContainsKey(id)) sourceComments.Add(id, comment);
        }
        var ids = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (OfficeXmlNode anchor in anchors) {
            if (anchor.WAttr("id") is not string oldId || !sourceComments.ContainsKey(oldId)) continue;
            if (!ids.TryGetValue(oldId, out string? newId)) newId = Import(oldId);
            anchor.SetAttribute(W, "id", newId);
        }

        OfficeXmlNode extensions = _sourceView.FirstPart(CommentsExtendedRelationship)?.Root ?? default;
        if (extensions.Exists) {
            var importedParagraphIds = new HashSet<string>(imported.SelectMany(ParagraphIds), StringComparer.OrdinalIgnoreCase);
            bool changed;
            do {
                changed = false;
                foreach (var comment in sourceComments) {
                    if (ids.ContainsKey(comment.Key)) continue;
                    string[] paragraphIds = ParagraphIds(comment.Value).ToArray();
                    bool isReply = extensions.Elements(W15, "commentEx").Any(extension =>
                        WordXmlNodes.Attribute(extension, W15, "paraId") is string id &&
                        paragraphIds.Contains(id, StringComparer.OrdinalIgnoreCase) &&
                        WordXmlNodes.Attribute(extension, W15, "paraIdParent") is string parent && importedParagraphIds.Contains(parent));
                    if (!isReply) continue;
                    Import(comment.Key);
                    importedParagraphIds.UnionWith(paragraphIds);
                    changed = true;
                }
            } while (changed);
        }

        return imported;

        string Import(string oldId) {
            string newId = next.ToString(CultureInfo.InvariantCulture);
            next = checked(next + 1);
            imported.Add(InsertStoryCopy(destination, sourceComments[oldId], sourcePart, destinationPart, newId));
            ids.Add(oldId, newId);
            return newId;
        }
    }

    private static IEnumerable<string> ParagraphIds(OfficeXmlNode comment) =>
        comment.WElements("p").Select(node => WordXmlNodes.Attribute(node, W14, "paraId")).OfType<string>();

    private void ImportCommentExtensions(List<OfficeXmlNode> comments, Dictionary<string, string> ids) {
        OfficeXmlNode source = _sourceView.FirstPart(CommentsExtendedRelationship)?.Root ?? default;
        if (source.IsNone || comments.Count == 0) return;
        var extensions = new Dictionary<string, OfficeXmlNode>(StringComparer.OrdinalIgnoreCase);
        foreach (OfficeXmlNode node in source.Elements(W15, "commentEx")) {
            if (WordXmlNodes.Attribute(node, W15, "paraId") is string id && !extensions.ContainsKey(id)) extensions.Add(id, node);
        }
        var originalIds = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var id in ids) originalIds[id.Value] = id.Key;

        OfficeXmlNode destination = default;
        foreach (string id in comments.SelectMany(ParagraphIds)) {
            string originalId = originalIds.TryGetValue(id, out string? original) ? original : id;
            if (!extensions.TryGetValue(originalId, out OfficeXmlNode extension)) continue;
            OfficeXmlNode clone = extension.Clone();
            WordXmlNodes.SetAttribute(clone, "w15", W15, "paraId", id);
            if (WordXmlNodes.Attribute(clone, W15, "paraIdParent") is string parent && ids.TryGetValue(parent, out string? replacement))
                WordXmlNodes.SetAttribute(clone, "w15", W15, "paraIdParent", replacement);

            if (destination.IsNone) destination = EnsureDestinationStory(CommentsExtendedRelationship).Root;
            destination.InsertBefore(clone, WordTableXml.TerminalExtension(destination));
        }
    }
}
