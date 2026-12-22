namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>The body height a vertically aligned page uses, the height it has, and its spaces between paragraphs.</summary>
    private readonly record struct PageBodyExtent(OfficeSectionVerticalAlignment Alignment, double Used, double Available, int Gaps) {
        // Leaves the last line inside the frame whatever the rounding of the sum above it.
        private const double Tolerance = .01D;
        private double Free => Math.Max(0D, Available - Used - Tolerance);

        public double TopOffset => Alignment switch {
            OfficeSectionVerticalAlignment.Center => Free / 2D,
            OfficeSectionVerticalAlignment.Bottom => Free,
            _ => 0D
        };

        public double GapSpacing =>
            Alignment == OfficeSectionVerticalAlignment.Justified && Gaps > 0 ? Free / Gaps : 0D;

        public static bool AreEqual(IReadOnlyDictionary<int, PageBodyExtent>? previous, IReadOnlyDictionary<int, PageBodyExtent> current) {
            if ((previous?.Count ?? 0) != current.Count) return false;
            foreach (KeyValuePair<int, PageBodyExtent> pair in current) {
                if (!previous!.TryGetValue(pair.Key, out PageBodyExtent other) || other.Gaps != pair.Value.Gaps || other.Alignment != pair.Value.Alignment ||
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
        private OfficeSectionVerticalAlignment pageAlignment;
        private PdfPageBreakMark pageBreakMark;

        private void StartPageVerticalAlignment() {
            pageTopOffset = pageGapSpacing = pageGapSpacingUsed = 0D;
            pageGapLimit = pageGapCount = 0;
            pageAlignment = currentOpts.VerticalContentAlignment;
            pageBreakMark = default;
            if (previousBodyExtents != null && previousBodyExtents.TryGetValue(pages.Count, out PageBodyExtent extent)) {
                pageTopOffset = extent.TopOffset;
                pageGapSpacing = extent.GapSpacing;
                pageGapLimit = extent.Gaps;
                yStart -= pageTopOffset;
                y = yStart;
            }
            lastGapY = y;
        }

        // Word justifies a page as soon as one of the sections sharing it asks for that, but centres it or moves it
        // down only when they all agree.
        private void CombinePageAlignment(OfficeSectionVerticalAlignment alignment) {
            if (alignment == pageAlignment) return;
            pageAlignment = alignment == OfficeSectionVerticalAlignment.Justified || pageAlignment == OfficeSectionVerticalAlignment.Justified
                ? OfficeSectionVerticalAlignment.Justified : OfficeSectionVerticalAlignment.Top;
        }

        /// <summary>Counts, and once known fills, the space between two paragraphs of a vertically justified page.</summary>
        private void AlignParagraphGap() {
            if (isRunningContent || currentPage == null || activeColumnFlow != null || activeContainerScopes.Count > 0 ||
                y >= lastGapY - .001D) return;
            pageGapCount++;
            if (pageGapCount <= pageGapLimit) {
                y -= pageGapSpacing;
                pageGapSpacingUsed += pageGapSpacing;
            }
            lastGapY = y;
        }

        private void RecordBodyExtent(double contentBottom) {
            if (isRunningContent || pageAlignment == OfficeSectionVerticalAlignment.Top) return;
            // Word leaves a page with footnotes at the top instead of centring it or moving it down.
            if (HasPageFootnotes && pageAlignment != OfficeSectionVerticalAlignment.Justified) return;
            double bodyBottom = currentPage!.Options.MarginBottom.ToPoints() + pageFootnoteHeight;
            double markHeight = Math.Max(0D, Math.Min(pageBreakMark.Height, contentBottom - bodyBottom));
            if (pageBreakMark.IsParagraph) contentBottom -= markHeight;
            // The gap before a paragraph that moved to the next page is not between two paragraphs of this one.
            if (pageGapCount > 0 && contentBottom >= lastGapY - .001D) {
                if (pageGapCount <= pageGapLimit) {
                    contentBottom += pageGapSpacing;
                    pageGapSpacingUsed -= pageGapSpacing;
                }
                pageGapCount--;
            }
            if (!pageBreakMark.IsParagraph) contentBottom -= markHeight;
            foreach (var table in floatingTables)
                if (ReferenceEquals(table.Page, currentPage)) contentBottom = Math.Min(contentBottom, table.Bottom);
            double used = yStart - contentBottom - pageGapSpacingUsed;
            double available = yStart + pageTopOffset - bodyBottom;
            if (used > .001D) BodyExtents[pages.Count] = new PageBodyExtent(pageAlignment, used, available, pageGapCount);
        }
    }
}
