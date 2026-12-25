using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>
        /// Moves anchor rectangles out of the page's links and, when the page options ask for an overlay,
        /// scales the page's own content and renders the overlay above it.
        /// </summary>
        private void ApplyPageOverlay() {
            LayoutResult.Page page = currentPage!;
            double pageHeight = page.Options.PageHeight.ToPoints();
            double pageWidth = page.Options.PageWidth.ToPoints();
            page.LayoutAnchors.Clear();
            for (int index = 0; index < page.Annotations.Count; index++) {
                LinkAnnotation annotation = page.Annotations[index];
                if (annotation.LayoutAnchor == null) continue;
                page.LayoutAnchors.Add(new PdfLayoutAnchorRectangle(annotation.LayoutAnchor,
                    annotation.X1, pageHeight - annotation.Y2, annotation.X2, pageHeight - annotation.Y1,
                    pageHeight - annotation.Y2 - annotation.LineAbove, pageHeight - annotation.Y1 + annotation.LineBelow));
            }
            if (page.LayoutAnchors.Count > 0) page.Annotations.RemoveAll(static annotation => annotation.LayoutAnchor != null);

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
