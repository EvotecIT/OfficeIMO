namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>The body height a vertically aligned page uses, the height it has, and its spaces between paragraphs.</summary>
    private readonly record struct PageBodyExtent(double Used, double Available, int Gaps) {
        // Leaves the last line inside the frame whatever the rounding of the sum above it.
        private const double Tolerance = .01D;
        private double Free => Math.Max(0D, Available - Used - Tolerance);

        public double GetTopOffset(OfficeSectionVerticalAlignment alignment) => alignment switch {
            OfficeSectionVerticalAlignment.Center => Free / 2D,
            OfficeSectionVerticalAlignment.Bottom => Free,
            _ => 0D
        };

        public double GetGapSpacing(OfficeSectionVerticalAlignment alignment) =>
            alignment == OfficeSectionVerticalAlignment.Justified && Gaps > 0 ? Free / Gaps : 0D;

        public static bool AreEqual(IReadOnlyDictionary<int, PageBodyExtent>? previous, IReadOnlyDictionary<int, PageBodyExtent> current) {
            if ((previous?.Count ?? 0) != current.Count) return false;
            foreach (KeyValuePair<int, PageBodyExtent> pair in current) {
                if (!previous!.TryGetValue(pair.Key, out PageBodyExtent other) || other.Gaps != pair.Value.Gaps ||
                    Math.Abs(other.Used - pair.Value.Used) > Tolerance || Math.Abs(other.Available - pair.Value.Available) > Tolerance) return false;
            }
            return true;
        }
    }

    private sealed partial class LayoutContext {
        // Aligned pages are laid out twice: once from the top to learn how much of the page the body uses, then
        // from the resulting start, so everything on the page, links and drawings included, has its final position.
        private readonly IReadOnlyDictionary<int, PageBodyExtent>? previousBodyExtents;
        internal Dictionary<int, PageBodyExtent> BodyExtents { get; } = new();
        private double pageTopOffset, pageGapSpacing, pageGapSpacingUsed, lastGapY;
        private int pageGapLimit, pageGapCount;

        private void StartPageVerticalAlignment() {
            pageTopOffset = pageGapSpacing = pageGapSpacingUsed = 0D;
            pageGapLimit = pageGapCount = 0;
            if (previousBodyExtents != null && previousBodyExtents.TryGetValue(pages.Count, out PageBodyExtent extent)) {
                pageTopOffset = extent.GetTopOffset(currentOpts.VerticalContentAlignment);
                pageGapSpacing = extent.GetGapSpacing(currentOpts.VerticalContentAlignment);
                pageGapLimit = extent.Gaps;
                yStart -= pageTopOffset;
                y = yStart;
            }
            lastGapY = y;
        }

        /// <summary>Counts, and once known fills, the space between two paragraphs of a vertically justified page.</summary>
        private void AlignParagraphGap() {
            if (isRunningContent || currentPage == null || activeColumnFlow != null || activeContainerScopes.Count > 0 ||
                currentPage.Options.VerticalContentAlignment != OfficeSectionVerticalAlignment.Justified || y >= lastGapY - .001D) return;
            pageGapCount++;
            if (pageGapCount <= pageGapLimit) {
                y -= pageGapSpacing;
                pageGapSpacingUsed += pageGapSpacing;
            }
            lastGapY = y;
        }

        private void RecordBodyExtent(double contentBottom) {
            if (isRunningContent || currentPage!.Options.VerticalContentAlignment == OfficeSectionVerticalAlignment.Top) return;
            // The gap before a paragraph that moved to the next page is not between two paragraphs of this one.
            if (pageGapCount > 0 && contentBottom >= lastGapY - .001D) {
                if (pageGapCount <= pageGapLimit) {
                    contentBottom += pageGapSpacing;
                    pageGapSpacingUsed -= pageGapSpacing;
                }
                pageGapCount--;
            }
            foreach (var table in floatingTables)
                if (ReferenceEquals(table.Page, currentPage)) contentBottom = Math.Min(contentBottom, table.Bottom);
            double used = yStart - contentBottom - pageGapSpacingUsed;
            double available = yStart + pageTopOffset - currentPage.Options.MarginBottom.ToPoints() - pageFootnoteHeight;
            if (used > .001D) BodyExtents[pages.Count] = new PageBodyExtent(used, available, pageGapCount);
        }
    }
}
