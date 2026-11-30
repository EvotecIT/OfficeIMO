using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private static byte[] RemoveExportedSlideLinks(byte[] markup, OfficeXmlNamespaces.Table namespaces,
        HashSet<string> omittedSlideLinks) {
        OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, namespaces);
        var root = new OfficeXmlNode(tree, tree.Root);
        bool edited = false;
        foreach (OfficeXmlNode action in DrawingContent(root).ToArray()) {
            if (action.NamespaceId != OfficeXmlNamespaces.DrawingML || Array.IndexOf(SlideActionMarkup.Names, action.LocalName) < 0 ||
                action.Attribute(OfficeXmlNamespaces.Relationships, "id") is not { } id || !omittedSlideLinks.Contains(id) ||
                !IsOwnedSlideLink(action)) continue;
            tree.RemoveKeepingAdjacentMarkup(action.Node);
            edited = true;
        }
        if (!edited) return markup;
        RemoveDrawingIndentation(tree);
        return tree.WriteFragment(tree.Root);
    }

    private static void PruneExportedSlideAudio(List<CopiedSlidePart> copies, OfficeXmlNamespaces.Table namespaces) {
        for (int index = 0; index < copies.Count; index++) {
            CopiedSlidePart part = copies[index];
            if (!IsOpenXmlDrawingPart(part.ContentType) || !part.Relationships.Any(IsAudio)) continue;
            OfficeXmlTree tree = OfficeXmlTree.Parse(part.Bytes, part.Bytes.Length, namespaces);
            var root = new OfficeXmlNode(tree, tree.Root);
            copies[index] = part with {
                Relationships = part.Relationships.Where(relationship => !IsAudio(relationship) ||
                    OpenXml.PowerPointPartRef.ReferencesRelationship(root, relationship.Id)).ToArray()
            };
        }
        static bool IsAudio(CopiedPartRelationship relationship) =>
            !relationship.External && relationship.Type == AudioDataRelationshipType;
    }

    private static void RemoveUnreferencedImportedMedia(List<CopiedSlidePart> copies, OfficeOpcEditablePackage? written = null) {
        var references = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
        foreach (CopiedSlidePart part in copies) {
            foreach (CopiedPartRelationship relationship in part.Relationships) {
                if (!relationship.External && IsMediaReferenceType(relationship.Type)) references.Add(PartIdentity(relationship.Target));
            }
        }
        copies.RemoveAll(part => {
            if (!part.Name.StartsWith("/media/mediadata", StringComparison.Ordinal) || references.Contains(PartIdentity(part.Name))) return false;
            written?.DeletePart(part.Name);
            return true;
        });
    }
}
