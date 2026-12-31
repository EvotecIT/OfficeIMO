namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private bool CreatesOutlineEntry(HeadingBlock heading) =>
            currentOpts.CreateOutlineFromHeadings && !heading.IsTitle && heading.Style?.OutlinedByPageMark != true;

        /// <summary>Adds the link targets and outline entries of the page marks in an anchor, where its run was laid out.</summary>
        private void AddPageMarkNavigation(LayoutResult.Page page, LinkAnnotation anchor) {
            if (documentOptions.PageMarkNavigation is not { } navigation) return;
            PageStructElement? structure = anchor.StructureParentElement;
            if (structure?.ParentElement is { } parent && parent.StructureType.Length > 0 && parent.StructureType[0] == 'H') structure = parent;
            // PDF/UA-2 takes only targets inside tagged content, which headers and footers are not.
            if (structure == null && documentOptions.ComplianceProfile == PdfComplianceProfile.PdfUa2) return;
            foreach (int mark in PdfTextRun.ReadPageMarks(anchor.LayoutAnchor!)) {
                if (navigation.TryGetDestination(mark, out string? name))
                    page.NamedDestinations.Add(new PageNamedDestination { Name = name!, Y = anchor.Y2, StructureElement = structure, PageMark = mark });
                if (navigation.TryGetOutlineEntry(mark, out (string Title, int Level) entry))
                    page.Bookmarks.Add(new PageBookmark { Title = entry.Title, Level = entry.Level, Y = anchor.Y2, StructureElement = structure,
                        PageMark = mark, DocumentOrder = mark });
            }
        }

        /// <summary>
        /// Text such as a header or a repeated table row can be on many pages; its first place counts. A target that the flow placed
        /// itself stays instead of that of a mark.
        /// </summary>
        private void KeepFirstPageMarkNavigation(IReadOnlyList<LayoutResult.Page> pages) {
            if (documentOptions.PageMarkNavigation == null) return;
            var names = new HashSet<string>(pages.SelectMany(page => page.NamedDestinations).Where(item => item.PageMark == null)
                .Select(item => item.Name), StringComparer.Ordinal);
            var entries = new HashSet<int>();
            foreach (LayoutResult.Page page in pages) {
                page.NamedDestinations.RemoveAll(item => item.PageMark != null && !names.Add(item.Name));
                page.Bookmarks.RemoveAll(item => item.PageMark is { } mark && !entries.Add(mark));
            }
        }
    }
}
