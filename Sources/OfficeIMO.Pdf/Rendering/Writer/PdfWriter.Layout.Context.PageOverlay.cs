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

        private static (double Top, double Bottom) GetAnchoredLineExtent(LinkAnnotation annotation, List<LinkAnnotation> spaces, ref int remainingChecks) {
            double top = annotation.Y2 + annotation.LineAbove, bottom = annotation.Y1 - annotation.LineBelow;
            for (int index = 0; index < spaces.Count; index++) {
                if (--remainingChecks < 0) throw new System.IO.InvalidDataException("Page overlay exceeds the line spacing work limit.");
                LinkAnnotation space = spaces[index];
                if (space.LineFlow != annotation.LineFlow) continue;
                if (space.LayoutAnchor == SpaceAboveLineAnchor && space.Y2 > top && Math.Abs(space.Y1 - top) < 0.01D) top = space.Y2;
                else if (space.LayoutAnchor == SpaceBelowLineAnchor && space.Y1 < bottom && Math.Abs(space.Y2 - bottom) < 0.01D) bottom = space.Y1;
                else continue;
                // Another space can touch the line now. Each one has to extend it, so a space thinner than the tolerance counts once.
                index = -1;
            }
            return (top, bottom);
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
            int remainingChecks = 4_194_304;
            List<LinkAnnotation> spaces = page.Annotations.Where(static annotation => annotation.LayoutAnchor is SpaceAboveLineAnchor or SpaceBelowLineAnchor).ToList();
            for (int index = 0; index < page.Annotations.Count; index++) {
                LinkAnnotation annotation = page.Annotations[index];
                if (annotation.LayoutAnchor is null or SpaceAboveLineAnchor or SpaceBelowLineAnchor) continue;
                (double lineTop, double lineBottom) = GetAnchoredLineExtent(annotation, spaces, ref remainingChecks);
                page.LayoutAnchors.Add(new PdfLayoutAnchorRectangle(annotation.LayoutAnchor,
                    annotation.X1, pageHeight - annotation.Y2, annotation.X2, pageHeight - annotation.Y1,
                    pageHeight - lineTop, pageHeight - lineBottom));
            }
            if (page.LayoutAnchors.Count + spaces.Count > 0) page.Annotations.RemoveAll(static annotation => annotation.LayoutAnchor != null);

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
            if (scale > 0D && !double.IsInfinity(scale) &&
                (Math.Abs(scale - 1D) > 1e-9 || Math.Abs(overlay.ContentLeft) > 1e-9 || Math.Abs(overlay.ContentTop) > 1e-9)) {
                // Top-left placement in PDF space: the page's top edge lands ContentTop below the paper's top.
                var transform = new OfficeTransform(scale, 0D, 0D, scale, overlay.ContentLeft,
                    pageHeight - overlay.ContentTop - scale * pageHeight);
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

            if (overlay.Items.Count == 0) return;
            int start = sb.Length;
            RenderCanvasItems(overlay.Items);
            page.OverlayContent = pageContents.Store(sb.ToString(start, sb.Length - start));
            sb.Length = start;
            // Overlay text is not anchored, but a host may pass anchored runs; they are never links.
            page.Annotations.RemoveAll(static annotation => annotation.LayoutAnchor != null);
        }
    }

    internal static double MeasureCanvasTextBoxHeight(IReadOnlyList<PdfTextRun> runs, double width, PdfCanvasTextBoxStyle style,
        PdfCreateOptions options, CancellationToken cancellationToken) {
        var prepared = PrepareCanvasTextBoxText(runs, width, style, options, cancellationToken: cancellationToken);
        return prepared.TextTopInset + prepared.ContentHeight + style.EffectivePaddingTop + style.EffectivePaddingBottom;
    }
}
