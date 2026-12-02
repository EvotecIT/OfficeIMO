using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private bool TryPlanSlideModernCommentRemoval(OfficeOpcEditablePackage package, PackageSlideList slides, string removedSlide,
        out IReadOnlyList<string> removedAuthors) {
        removedAuthors = Array.Empty<string>();
        var orderedAuthors = new List<string>();
        var seenAuthors = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (!VisitReviewLists(removedSlide, ModernReviewCommentsRelationship, "cmLst", list => {
                foreach (OfficeXmlNode comment in ModernReviewChildren(list, "cm")) {
                    AddAuthor(comment);
                    foreach (OfficeXmlNode reply in ModernReviewChildren(ModernReviewChild(comment, "replyLst"), "reply")) AddAuthor(reply);
                }
            })) return false;
        if (orderedAuthors.Count == 0) return true;

        // Resolve and read every directory and comment list before changing the slide order.
        if (!VisitReviewLists(slides.Main, ModernReviewAuthorsRelationship, "authorLst", static _ => { })) return false;
        foreach ((_, _, string part) in slides.Entries) {
            if (OfficeAsciiIgnoreCaseComparer.Instance.Equals(part, removedSlide)) continue;
            if (!VisitReviewLists(part, ModernReviewCommentsRelationship, "cmLst", static _ => { })) return false;
        }
        removedAuthors = orderedAuthors;
        return true;

        bool VisitReviewLists(string owner, string type, string name, Action<OfficeXmlNode> visit) {
            if (ReadEditablePackageRelationships(package, owner) is not { } relationships) return false;
            foreach (OfficeOpcRelationship link in relationships) {
                if (link.IsExternal || link.Type != type) continue;
                if (link.TargetPartName is not { } target || GetPackageXml(target) is not { } tree) return false;
                var root = new OfficeXmlNode(tree, tree.Root);
                if (!root.Is(ModernReviewNamespace, name)) return false;
                visit(root);
            }
            return true;
        }

        void AddAuthor(OfficeXmlNode comment) {
            string? id = comment.Attribute("authorId");
            if (!string.IsNullOrWhiteSpace(id) && seenAuthors.Add(id!)) orderedAuthors.Add(id!);
        }
    }
}
