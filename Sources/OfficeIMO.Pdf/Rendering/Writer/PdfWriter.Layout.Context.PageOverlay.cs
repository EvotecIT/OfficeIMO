using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        // Space above or below a line that is laid out on its own, such as the spacing before an empty paragraph or a
        // paragraph's border. The page's overlay counts it as part of the line of the same text flow that it touches.
        private const string SpaceAboveLineAnchor = "\u0001above";
        private const string SpaceBelowLineAnchor = "\u0001below";

        // A story placed on the page, such as a header or a text frame, has a layout context of its own. Lines of
        // tables and side-by-side columns have no flow here, since no space of this kind belongs to them.
        private (object Flow, int Column) CurrentLineFlow => activeColumnFlow is { } columns ? (columns, columns.ColumnIndex) : (this, 0);

        private void SetLineFlow(int annotationStart) {
            List<LinkAnnotation> annotations = currentPage!.Annotations;
            for (int index = annotationStart; index < annotations.Count; index++)
                if (annotations[index].LayoutAnchor != null) annotations[index].LineFlow = CurrentLineFlow;
        }

        private void AddLineSpace(double top, double bottom, bool aboveLine) {
            if (top - bottom <= 0.001D || currentPage?.Options.PageOverlay == null) return;
            double left = currentOpts.MarginLeft.ToPoints();
            currentPage.Annotations.Add(new LinkAnnotation { X1 = left, X2 = left, Y1 = bottom, Y2 = top, LineFlow = CurrentLineFlow,
                LayoutAnchor = aboveLine ? SpaceAboveLineAnchor : SpaceBelowLineAnchor });
        }

        // Resolve touching spacers once per flow. In descending order the end of every extending
        // spacer has already been resolved. Negate coordinates for the downward sweep.
        private static Dictionary<double, double> LineExtents(IEnumerable<LinkAnnotation> flow, bool above) {
            var edges = new List<(double Start, double End)>();
            var positions = new SortedSet<double>();
            foreach (LinkAnnotation item in flow) {
                if (item.LayoutAnchor is SpaceAboveLineAnchor or SpaceBelowLineAnchor) {
                    if (above != (item.LayoutAnchor == SpaceAboveLineAnchor)) continue;
                    double end = above ? item.Y2 : -item.Y1;
                    edges.Add((above ? item.Y1 : -item.Y2, end));
                    positions.Add(end);
                } else positions.Add(above ? item.Y2 + item.LineAbove : item.LineBelow - item.Y1);
            }
            var result = new Dictionary<double, double>();
            if (edges.Count == 0) return result;
            var entering = Enumerable.Range(0, edges.Count).OrderByDescending(i => Math.Min(edges[i].Start + .01D, edges[i].End)).ToArray();
            var leaving = Enumerable.Range(0, edges.Count).OrderByDescending(i => edges[i].Start).ToArray();
            var active = new SortedSet<int>();
            int add = 0, remove = 0;
            foreach (double position in positions.Reverse()) {
                while (add < entering.Length && edges[entering[add]].Start + .01D > position && edges[entering[add]].End > position)
                    active.Add(entering[add++]);
                while (remove < leaving.Length && edges[leaving[remove]].Start - .01D >= position)
                    active.Remove(leaving[remove++]);
                if (active.Count == 0) continue;
                double end = edges[active.Min].End;
                result[position] = result.TryGetValue(end, out double resolved) ? resolved : end;
            }
            return result;
        }

        /// <summary>
        /// Moves anchor rectangles out of the page's links and, when the page options ask for an overlay,
        /// scales the page's own content and renders the overlay above it.
        /// </summary>
        private void ApplyPageOverlay() {
            LayoutResult.Page page = currentPage!;
            double pageHeight = page.Options.PageHeight.ToPoints();
            double pageWidth = page.Options.PageWidth.ToPoints();
            page.LayoutAnchors.Clear();
            var extents = page.Annotations.Where(a => a.LayoutAnchor != null && a.LineFlow.HasValue)
                .GroupBy(a => a.LineFlow!.Value)
                .Where(group => group.Any(a => a.LayoutAnchor is SpaceAboveLineAnchor or SpaceBelowLineAnchor))
                .ToDictionary(group => group.Key, group => (Above: LineExtents(group, true), Below: LineExtents(group, false)));
            for (int index = 0; index < page.Annotations.Count; index++) {
                LinkAnnotation annotation = page.Annotations[index];
                if (annotation.LayoutAnchor is null or SpaceAboveLineAnchor or SpaceBelowLineAnchor) continue;
                double lineTop = annotation.Y2 + annotation.LineAbove, lineBottom = annotation.Y1 - annotation.LineBelow;
                if (annotation.LineFlow is { } flow && extents.TryGetValue(flow, out var spacing)) {
                    if (spacing.Above.TryGetValue(lineTop, out double top)) lineTop = top;
                    if (spacing.Below.TryGetValue(-lineBottom, out double bottom)) lineBottom = -bottom;
                }
                page.LayoutAnchors.Add(new PdfLayoutAnchorRectangle(annotation.LayoutAnchor,
                    annotation.X1, pageHeight - annotation.Y2, annotation.X2, pageHeight - annotation.Y1,
                    pageHeight - lineTop, pageHeight - lineBottom));
                AddPageMarkNavigation(page, annotation);
            }
            if (page.LayoutAnchors.Count + extents.Count > 0) page.Annotations.RemoveAll(static annotation => annotation.LayoutAnchor != null);

            Func<PdfPageOverlayContext, PdfPageOverlay?>? callback = page.Options.PageOverlay;
            page.ContentTransform = null;
            page.OverlayContent = null;
            if (callback == null) return;
            PdfCreateOptions measureOptions = page.Options;
            var context = new PdfPageOverlayContext(pages.Count, pageWidth, pageHeight, page.Options.MarginLeft.ToPoints(),
                page.Options.MarginRight.ToPoints(), page.LayoutAnchors.ToArray(),
                (runs, width, style) => MeasureCanvasTextBoxHeight(runs, width, style, measureOptions, cancellationToken));
            PdfPageOverlay? overlay = callback(context);
            if (overlay == null) return;

            double scale = overlay.ContentScale;
            bool placed = scale > 0D && !double.IsInfinity(scale) &&
                (Math.Abs(scale - 1D) > 1e-9 || Math.Abs(overlay.ContentLeft) > 1e-9 || Math.Abs(overlay.ContentTop) > 1e-9);
            // Top-left placement in PDF space: the page's top edge lands ContentTop below the paper's top.
            OfficeTransform transform = placed
                ? new OfficeTransform(scale, 0D, 0D, scale, overlay.ContentLeft, pageHeight - overlay.ContentTop - scale * pageHeight)
                : OfficeTransform.Identity;

            if (overlay.Items.Count > 0) {
                int start = sb.Length;
                // The items lie on the page at full size and may reach beyond it, onto the paper a shrunk page leaves free.
                _canvasClipDepth++;
                _overlayPaper = PaperOnPage(transform, pageWidth, pageHeight);
                try {
                    RenderCanvasItems(overlay.Items);
                } finally {
                    _overlayPaper = null;
                    _canvasClipDepth--;
                }
                CompleteTableShadows(start);
                page.OverlayContent = pageContents.Store(sb.ToString(start, sb.Length - start));
                sb.Length = start;
                // Overlay text is not anchored, but a host may pass anchored runs; they are never links.
                page.Annotations.RemoveAll(static annotation => annotation.LayoutAnchor != null);
            }

            if (placed) {
                page.ContentTransform = transform;
                TransformCanvasRectangles(page.Annotations, 0, transform);
                TransformCanvasRectangles(page.TextAnnotations, 0, transform);
                TransformCanvasRectangles(page.FreeTextAnnotations, 0, transform);
                TransformCanvasRectangles(page.HighlightAnnotations, 0, transform);
                TransformCanvasRectangles(page.FormFields, 0, transform);
                foreach (PageBookmark bookmark in page.Bookmarks) {
                    bookmark.X = transform.M11 * bookmark.X + transform.OffsetX;
                    bookmark.Y = transform.M22 * bookmark.Y + transform.OffsetY;
                }
                foreach (PageNamedDestination destination in page.NamedDestinations) {
                    destination.X = transform.M11 * destination.X + transform.OffsetX;
                    destination.Y = transform.M22 * destination.Y + transform.OffsetY;
                }
                foreach (PageSection section in page.Sections) section.Y = transform.M22 * section.Y + transform.OffsetY;
            }
        }

        /// <summary>The paper around the overlay that is being drawn, on the page at full size, or null for page content.</summary>
        private TableCellContentFrame? _overlayPaper;

        private static TableCellContentFrame? PaperOnPage(OfficeTransform pageToPaper, double paperWidth, double paperHeight) {
            if (!pageToPaper.TryInvert(out OfficeTransform paperToPage)) return null;
            (double left, double bottom, double right, double top) = paperToPage.TransformRectangleBounds(0D, 0D, paperWidth, paperHeight);
            return new TableCellContentFrame(left, top, right - left, top - bottom);
        }
    }

    internal static double MeasureCanvasTextBoxHeight(IReadOnlyList<PdfTextRun> runs, double width, PdfCanvasTextBoxStyle style,
        PdfCreateOptions options, CancellationToken cancellationToken) {
        var prepared = PrepareCanvasTextBoxText(runs, width, style, options, cancellationToken: cancellationToken);
        return prepared.TextTopInset + prepared.ContentHeight + style.EffectivePaddingTop + style.EffectivePaddingBottom;
    }
}
