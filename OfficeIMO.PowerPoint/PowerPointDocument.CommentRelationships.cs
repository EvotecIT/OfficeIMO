using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const string ModernCommentExtensionUri = "{6950BFC3-D8DA-4A85-94F7-54DA5524770B}";

        // The slide's extension points to the threaded comments part through the slide relationship.
        private static void EnsureModernCommentRelationship(PowerPointPartRef slide, PowerPointPartRef part) {
            const int p = OfficeXmlNamespaces.PresentationML;
            const int r = OfficeXmlNamespaces.Relationships;
            string relationship = slide.RelationshipIdOf(part, ModernReviewCommentsRelationship)
                ?? throw new InvalidOperationException("The comment part is not attached to its slide.");
            OfficeXmlNode root = slide.Root;
            if (root.IsNone) throw new InvalidOperationException("The comment slide has no root element.");
            OfficeXmlNode list = root.GetOrAddChild(p, "extLst", PSlideView.Order);
            OfficeXmlNode target = default;
            foreach (OfficeXmlNode extension in list.Children(p, "ext")) {
                if (!IsModernCommentExtension(extension)) continue;
                foreach (OfficeXmlNode reference in ModernReviewChildren(extension, "commentRel")) {
                    if (reference.Attribute(r, "id") == relationship) return;
                }
                if (target.IsNone && extension.FirstChild.IsNone) target = extension;
            }
            if (target.IsNone) {
                target = list.AppendNew(p, "ext");
                target.SetAttribute("uri", ModernCommentExtensionUri);
            }
            AppendModernReviewElement(target, "commentRel").SetAttribute(r, "id", relationship);
            slide.MarkEdited();
        }

        internal static void RemoveModernCommentRelationship(PowerPointPartRef slide, PowerPointPartRef part) {
            const int p = OfficeXmlNamespaces.PresentationML;
            const int r = OfficeXmlNamespaces.Relationships;
            string? relationship = slide.RelationshipIdOf(part, ModernReviewCommentsRelationship);
            if (relationship == null) return;
            OfficeXmlNode list = slide.Root.Child(p, "extLst");
            foreach (OfficeXmlNode extension in list.Children(p, "ext").ToList()) {
                if (!IsModernCommentExtension(extension)) continue;
                OfficeXmlNode[] references = ModernReviewChildren(extension, "commentRel")
                    .Where(reference => reference.Attribute(r, "id") == relationship).ToArray();
                if (references.Length == 0) continue;
                foreach (OfficeXmlNode reference in references) reference.Remove();
                if (IsEmptyReviewContainer(extension, allowUri: true)) extension.Remove();
            }
            if (IsEmptyReviewContainer(list)) list.Remove();
            slide.MarkEdited();
        }

        private static bool IsModernCommentExtension(OfficeXmlNode extension) =>
            string.Equals(extension.Attribute("uri"), ModernCommentExtensionUri, StringComparison.OrdinalIgnoreCase);

    }
}
