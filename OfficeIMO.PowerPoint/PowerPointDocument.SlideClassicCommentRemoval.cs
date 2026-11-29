using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private sealed record SlideClassicCommentRemoval(List<(OfficeXmlNode Author, uint? LastIndex)> Changes,
        ClassicCommentPartDeletion? DeleteAuthorPart);

    private bool TryPlanSlideClassicCommentRemoval(OfficeOpcEditablePackage package, PackageSlideList slides, string removedSlide,
        out SlideClassicCommentRemoval? plan, out bool hasModernComments) {
        plan = null;
        hasModernComments = false;
        string relationshipPart = OfficeOpcPartNames.GetRelationshipsPartName(removedSlide);
        if (!package.PartExists(relationshipPart)) return true;
        OfficeXmlTree relationships = package.GetXml(relationshipPart);
        bool hasClassic = false;
        const int rel = OfficeXmlNamespaces.PackageRelationships;
        for (int node = relationships.FindChild(relationships.Root, rel, "Relationship"); node != OfficeXmlTree.NoNode;
             node = relationships.FindNextSibling(node, rel, "Relationship")) {
            string? type = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Type");
            if (type == ModernReviewCommentsRelationship) {
                hasModernComments = true;
                continue;
            }
            if (type?.EndsWith("/comments", StringComparison.OrdinalIgnoreCase) != true) continue;
            if (type != ClassicCommentsRelationship) return false;
            hasClassic = true;
        }
        if (!hasClassic) return true;
        if (!TryReadClassicCommentMutationPart(package, removedSlide, ClassicCommentsRelationship, "cmLst",
            out _, out _, out OfficeXmlNode removedComments)) return false;

        var affected = new Dictionary<uint, uint?>();
        foreach (OfficeXmlNode comment in removedComments.Children(ClassicCommentNamespace, "cm")) {
            if (!HasTransitionalClassicCommentName(comment)) return false;
            if (ReadClassicUnsigned(comment, "authorId") is uint id && !affected.ContainsKey(id)) affected.Add(id, null);
        }
        if (affected.Count == 0) return true;
        if (!TryReadClassicCommentMutationPart(package, slides.Main, ClassicAuthorsRelationship, "cmAuthorLst",
            out var mainLinks, out string? authorsPart, out OfficeXmlNode authors)) return false;

        foreach ((_, _, string part) in slides.Entries) {
            if (OfficeAsciiIgnoreCaseComparer.Instance.Equals(part, removedSlide)) continue;
            if (!TryReadClassicCommentMutationPart(package, part, ClassicCommentsRelationship, "cmLst",
                out _, out _, out OfficeXmlNode comments)) return false;
            foreach (OfficeXmlNode comment in comments.Children(ClassicCommentNamespace, "cm")) {
                if (!HasTransitionalClassicCommentName(comment)) return false;
                if (ReadClassicUnsigned(comment, "authorId") is uint id && affected.TryGetValue(id, out uint? last)) {
                    affected[id] = Math.Max(last.GetValueOrDefault(), ReadClassicUnsigned(comment, "idx") ?? 0);
                }
            }
        }

        var changes = new List<(OfficeXmlNode Author, uint? LastIndex)>();
        var seen = new HashSet<uint>();
        int retained = 0;
        foreach (OfficeXmlNode author in authors.Children(ClassicCommentNamespace, "cmAuthor")) {
            if (!HasTransitionalClassicCommentName(author)) return false;
            if (ReadClassicUnsigned(author, "id") is not uint id || !seen.Add(id) || !affected.TryGetValue(id, out uint? last)) {
                retained++;
                continue;
            }
            if (last.HasValue) retained++;
            changes.Add((author, last));
        }

        ClassicCommentPartDeletion? deletion = null;
        if (retained == 0 && authorsPart != null) {
            deletion = PlanClassicCommentPartDeletion(package, slides.Main, authorsPart, mainLinks!, ClassicAuthorsRelationship);
            if (deletion == null) return false;
        }
        if (!CanMutateClassicCommentRelationships(package, null, deletion)) return false;
        plan = new SlideClassicCommentRemoval(changes, deletion);
        return true;
    }

    private void ApplySlideClassicCommentRemoval(OfficeOpcEditablePackage package, SlideClassicCommentRemoval plan) {
        if (plan.DeleteAuthorPart is { } deletion) {
            DeleteClassicCommentPart(package, deletion);
            InvalidatePackageRelationships();
            return;
        }
        foreach ((OfficeXmlNode author, uint? lastIndex) in plan.Changes) {
            if (lastIndex.HasValue) author.SetUInt32Attribute("lastIdx", lastIndex.Value);
            else author.Remove();
        }
    }
}
