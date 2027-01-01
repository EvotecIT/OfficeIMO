namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>Indexes final structure membership for one write, retaining both independent parent representations.</summary>
    private sealed class StructureChildIndex {
        // The children of all elements that are named as a parent object, one parent after another.
        private readonly PageStructElement[] _referenced;
        // The children that name their parent by its place on the page. They never leave it, so only the page
        // that is being written has them.
        private LayoutResult.Page? _page;
        private List<PageStructElement>?[] _local = Array.Empty<List<PageStructElement>?>();

        internal StructureChildIndex(IReadOnlyList<LayoutResult.Page> pages) {
            int total = 0;
            foreach (LayoutResult.Page page in pages) {
                foreach (PageStructElement child in page.StructElements) {
                    if (child.ParentElement is not { } parent) continue;
                    parent.ReferencedChildCount++;
                    total++;
                }
            }
            _referenced = new PageStructElement[total];
            // Filled from the end, so that the start of a parent's room moves down to its first child.
            int end = total;
            for (int pageIndex = pages.Count - 1; pageIndex >= 0; pageIndex--) {
                List<PageStructElement> elements = pages[pageIndex].StructElements;
                for (int index = elements.Count - 1; index >= 0; index--) {
                    if (elements[index].ParentElement is not { } parent) continue;
                    if (parent.ReferencedChildStart < 0) {
                        parent.ReferencedChildStart = end;
                        end -= parent.ReferencedChildCount;
                    }
                    _referenced[--parent.ReferencedChildStart] = elements[index];
                }
            }
        }

        internal List<int> GetChildren(LayoutResult.Page page, PageStructElement element, int elementIndex) {
            if (!ReferenceEquals(_page, page)) IndexPage(page);
            List<PageStructElement>? local = _local[elementIndex];
            int referenced = element.ReferencedChildCount;
            var children = new List<PageStructElement>((local?.Count ?? 0) + referenced);
            if (local != null) children.AddRange(local);
            for (int index = 0; index < referenced; index++) children.Add(_referenced[element.ReferencedChildStart + index]);
            // Local membership comes first. Reference-parent membership follows
            // in page/source order, including entries present in both sets.
            // Sorting owns a fresh list and cannot reorder the stored index.
            return OrderStructureChildren(children);
        }

        private void IndexPage(LayoutResult.Page page) {
            _page = page;
            _local = new List<PageStructElement>?[page.StructElements.Count];
            foreach (PageStructElement child in page.StructElements) {
                if (child.ParentElementIndex is int index && index >= 0 && index < _local.Length)
                    (_local[index] ??= new List<PageStructElement>()).Add(child);
            }
        }
    }
}
