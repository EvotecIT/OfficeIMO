namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// Merges structure leaves whose marked content can belong to their parent without changing what the tree says.
    /// A canvas text Span carries no attributes, so as the only child of a paragraph, heading, label or cell its
    /// content is the parent's own content. A paragraph an adapter generated around loose cell text is likewise the
    /// cell's content. Merged leaves write no object; their object number resolves to the element that owns the content.
    /// </summary>
    private static void MergeStructureLeaves(IReadOnlyList<LayoutResult.Page> pages) {
        foreach (LayoutResult.Page page in pages) {
            foreach (PageStructElement leaf in page.StructElements) {
                if (!leaf.IsPlainCanvasTextSpan || leaf.StructureType != "Span" || !leaf.MarkedContentId.HasValue
                    || leaf.TreeChildCount > 0) continue;
                TryMergeStructureLeaf(leaf, leaf, IsTextStructureOwner);
            }
        }
        foreach (LayoutResult.Page page in pages) {
            foreach (PageStructElement paragraph in page.StructElements) {
                if (!paragraph.IsAnonymousBlock || paragraph.StructureType != "P" || paragraph.MergedInto != null) continue;
                PageStructElement? content = paragraph.MarkedContentId.HasValue && paragraph.TreeChildCount == 0
                    ? paragraph : paragraph.MergedContent;
                if (content == null) continue;
                TryMergeStructureLeaf(paragraph, content, IsCellStructureOwner);
            }
        }
    }

    private static void TryMergeStructureLeaf(PageStructElement leaf, PageStructElement content, Func<string, bool> acceptsOwner) {
        PageStructElement? owner = leaf.TreeParent;
        if (owner == null || leaf.IsOnSeveralPages || !HasNoOwnStructureAttributes(leaf)
            // A leaf with two different parents is left as written.
            || leaf.ParentElement != null && LocalStructureParent(leaf.TreePage!, leaf) is { } local && !ReferenceEquals(local, owner)
            || owner.IsOnSeveralPages || !acceptsOwner(owner.StructureType) || owner.MarkedContentId.HasValue
            || !HasNoOwnStructureAttributes(owner) || owner.MergedInto != null || owner.MergedContent != null
            || owner.TreeChildCount != 1 || !ReferenceEquals(owner.TreePage, leaf.TreePage)
            || !string.Equals(leaf.Language, owner.Language, StringComparison.Ordinal)) return;
        leaf.MergedInto = owner;
        owner.MergedContent = content;
    }

    /// <summary>
    /// Gives merged leaves the object number of the element that now owns their content, so parent-tree,
    /// destination and outline lookups still resolve.
    /// </summary>
    private static void AliasMergedStructureObjectIds(IReadOnlyList<LayoutResult.Page> pages) {
        foreach (LayoutResult.Page page in pages) {
            foreach (PageStructElement leaf in page.StructElements) {
                PageStructElement owner = leaf;
                while (owner.MergedInto is { } parent) owner = parent;
                leaf.ObjectId = owner.ObjectId;
            }
        }
    }

    private static bool HasNoOwnStructureAttributes(PageStructElement element) =>
        element.AnnotationObjectId == null && element.AdditionalAnnotationObjectIds == null
        && element.AlternativeText.Length == 0 && element.ActualText == null && element.AssociatedFiles.Count == 0
        && element.ListNumbering == null && !element.IsLinkLeadingWhitespace && !element.SpansPages;

    private static bool IsTextStructureOwner(string structureType) => structureType is "P" or "H" or "H1" or "H2" or "H3"
        or "H4" or "H5" or "H6" or "Lbl" or "LBody" or "Caption" or "TD" or "TH";

    private static bool IsCellStructureOwner(string structureType) => structureType is "TD" or "TH";
}
