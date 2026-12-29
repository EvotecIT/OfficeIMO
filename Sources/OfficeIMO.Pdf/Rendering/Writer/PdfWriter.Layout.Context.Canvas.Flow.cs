using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private double MeasureUnwrappedBlockWidth(IPdfBlock block) {
            double width = MeasureBlockPreferredWidth(block, currentOpts.PageWidth.ToPoints());
            return block is RichParagraphBlock paragraph && EffectiveParagraphStyle(paragraph) is { } style
                ? width + style.IndentStart.ToPoints() + style.IndentEnd.ToPoints() + Math.Max(0D, style.FirstLineIndent.ToPoints()) : width;
        }

        /// <summary>A frame that does not wrap its lines takes the width of the longest one.</summary>
        private PdfCanvasFlowItem FitUnwrappedWidth(PdfCanvasFlowItem item) =>
            item.UnwrappedAnchor != null && item.Blocks.Count > 0
                ? item.WithContentWidth(Math.Max(1D, item.Blocks.Max(MeasureUnwrappedBlockWidth)) + 0.01D) : item;

        private static string GetFrameStory(PdfCanvasFlowItem item) =>
            "Frame:" + System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(item).ToString(CultureInfo.InvariantCulture);

        /// <summary>The height of a positioned frame's blocks, or null when they can only be laid out.</summary>
        private double? MeasureCanvasFlow(PdfCanvasFlowItem item, double fontSize) {
            (string savedStory, int? savedPage, double? savedOrigin) = (pictureStory, picturePhysicalPage, pictureStoryOrigin);
            try {
                SetPictureStory(GetFrameStory(item), PicturePage, y);
                return MeasureBlockSequence(item.Blocks, item.X, item.Width, fontSize);
            } finally {
                (pictureStory, picturePhysicalPage, pictureStoryOrigin) = (savedStory, savedPage, savedOrigin);
            }
        }

        /// <summary>
        /// Lays out a positioned frame's blocks with the ordinary flow engine on a virtual page as wide
        /// as the real one and tall enough for the content, then moves that paint into the frame
        /// rectangle. The surrounding flow cursor does not move.
        /// </summary>
        private void RenderCanvasFlow(PdfCanvasFlowItem item) {
            EnsurePage();
            item = FitUnwrappedWidth(item);
            double pageWidth = currentOpts.PageWidth.ToPoints();
            double pageHeight = currentOpts.PageHeight.ToPoints();
            double? contentHeight = MeasureCanvasFlow(item, currentOpts.DefaultFontSize.ToPoints());
            double clipHeight = item.ClipHeight, clipX = item.ClipX, clipY = item.ClipY, moveX = 0D, moveY = 0D;
            if (item.GrowingFrameTurn != 0D && contentHeight is { } turned) {
                // The center of the grown frame is half the growth lower or, for a frame that lies on its side, further right.
                // The move is that offset turned back, less the offset that the growth itself gives the center.
                double offset = Math.Max(0D, item.FitHeight(turned) - item.StoredFrameHeight) / 2D;
                double angle = item.GrowingFrameTurn * Math.PI / 180D;
                double side = Math.Abs(item.GrowingFrameTurn % 180D);
                bool sideways = side >= 45D && side < 135D;
                moveX = offset * (sideways ? Math.Cos(angle) : Math.Sin(angle));
                moveY = offset * ((sideways ? -Math.Sin(angle) : Math.Cos(angle)) - 1D);
                clipX += moveX;
                clipY += moveY;
            } else if (contentHeight is { } stored) {
                moveY = item.FitOffset(stored);
                clipY += moveY;
            }
            if (item.Fit != null) {
                // The background reaches below the content by its inset. The frame may sit in moved coordinates,
                // so the page edge is left to clip it. Content that cannot be measured keeps a page of room.
                double grown = contentHeight is { } height ? item.FitHeight(height) : pageHeight;
                // Word also shrinks a box to its text. A turned one keeps its stored height as the least.
                if (item.GrowingFrameTurn != 0D) grown = Math.Max(item.StoredFrameHeight, grown);
                PdfFittedFrame fitted = item.Fit(item.ClipWidth, grown);
                if (fitted.Drawing != null || fitted.Shape != null) clipHeight = grown;
                if (fitted.Drawing is { } scene)
                    RenderCanvasDrawing(new PdfCanvasDrawingItem(
                        PdfDocument.CreateDrawingBlock(scene, OfficeAlignment.Left, spacingBefore: 0D, spacingAfter: 0D),
                        clipX, clipY, item.ClipWidth, clipHeight, 0D));
                else if (fitted.Shape is { } background)
                    RenderCanvasShape(new PdfCanvasShapeItem(
                        PdfDocument.CreateShapeBlock(background, OfficeAlignment.Left, spacingBefore: 0D, spacingAfter: 0D, null, null, null),
                        clipX, clipY, 0D));
                if (contentHeight != null && item.WithInsets(fitted) is var inner && !ReferenceEquals(inner, item)) {
                    item = inner;
                    contentHeight = MeasureCanvasFlow(item, currentOpts.DefaultFontSize.ToPoints());
                }
            }
            PdfCreateOptions frame = currentOpts.CreateRunningContentFrame(0D, 0D);
            frame.MarginLeft = OfficeLength.Points(item.X);
            frame.MarginRight = OfficeLength.Points(Math.Max(0D, pageWidth - item.X - item.Width));
            // The frame never paints running content, so the page header and footer offsets do not apply to it.
            frame.HeaderOffsetY = OfficeLength.Zero;
            frame.FooterOffsetY = OfficeLength.Zero;
            // The frame is its own story: body pictures on this page must not wrap its text, and its own
            // pictures must not wrap the body. Measuring and painting both use it.
            string frameStory = GetFrameStory(item);
            int framePage = PicturePage;
            double measured = contentHeight ?? pageHeight;
            double virtualHeight = Math.Ceiling(Math.Max(item.Height, measured)) + 1D;
            frame.PageHeight = OfficeLength.Points(virtualHeight);

            using var story = new LayoutContext(frame, cancellationToken: cancellationToken,
                sharedPageContents: pageContents, isRunningContent: isRunningContent,
                drawingPatternAnnotations: drawingPatternAnnotations, pictureAnchors: pictureAnchors, svgForms: svgForms);
            story.currentPage = currentPage;
            story.width = item.Width;
            story.yStart = virtualHeight;
            story.y = virtualHeight;
            story.currentVisiblePageNumber = currentVisiblePageNumber;
            story.currentPageGroupId = currentPageGroupId;
            story.firstOccurrences = firstOccurrences;
            story.flowOccurrence = flowOccurrence;
            story.SetPictureStory(frameStory, framePage, virtualHeight);
            LayoutResult.Page page = currentPage!;
            int firstImage = page.Images.Count;
            int firstAnnotation = page.Annotations.Count, firstTextAnnotation = page.TextAnnotations.Count;
            int firstFreeTextAnnotation = page.FreeTextAnnotations.Count, firstHighlightAnnotation = page.HighlightAnnotations.Count;
            int firstFormField = page.FormFields.Count, firstBookmark = page.Bookmarks.Count, firstDestination = page.NamedDestinations.Count;
            story.ProcessBlocks(item.Blocks.ToList());
            if (!ReferenceEquals(story.currentPage, currentPage) || story.pages.Count > 0)
                throw new InvalidOperationException("Positioned frame content left its frame page.");
            // Adds the pictures of table shadows, which are shared and counted like any other.
            story.ApplyDeferredTextLayers();
            if (isRunningContent)
                for (int index = firstImage; index < page.Images.Count; index++)
                    runningAssets.Share(page.Images[index], cancellationToken);
            usedBold |= story.usedBold;
            usedItalic |= story.usedItalic;
            usedBoldItalic |= story.usedBoldItalic;
            double clipBottom = pageHeight - clipY - clipHeight;
            // A frame that does not grow aligns its measured content within the content rectangle. Content taller
            // than the rectangle starts at its top whatever the alignment, as Word lays it out, unless it runs over it.
            double alignedY = item.Y;
            if (item.ContentAlignment > 0D && item.Fit == null && contentHeight is { } aligned)
                alignedY += (item.ContentRunsOver ? item.Height - aligned : Math.Max(0D, item.Height - aligned)) * item.ContentAlignment;
            double shift = pageHeight - alignedY - moveY - virtualHeight;
            // Interactive regions and destinations were placed on the virtual page; move them into the frame.
            // Enclosing canvas effects transform rectangles afterwards, but destinations only when created.
            OfficeTransform toFrame = OfficeTransform.Translate(moveX, shift);
            TransformCanvasRectangles(page.Annotations, firstAnnotation, toFrame);
            TransformCanvasRectangles(page.TextAnnotations, firstTextAnnotation, toFrame);
            TransformCanvasRectangles(page.FreeTextAnnotations, firstFreeTextAnnotation, toFrame);
            TransformCanvasRectangles(page.HighlightAnnotations, firstHighlightAnnotation, toFrame);
            TransformCanvasRectangles(page.FormFields, firstFormField, toFrame);
            // Content outside the frame is not painted, so its interactive regions must not remain either.
            if (!item.ContentRunsOver) {
                ClipFrameRectangles(page.Annotations, firstAnnotation, clipX, clipBottom, clipX + item.ClipWidth, clipBottom + clipHeight,
                    link => (link.X1, link.Y1, link.X2, link.Y2), (link, box) => { link.X1 = box.X1; link.Y1 = box.Y1; link.X2 = box.X2; link.Y2 = box.Y2; });
                ClipFrameRectangles(page.TextAnnotations, firstTextAnnotation, clipX, clipBottom, clipX + item.ClipWidth, clipBottom + clipHeight,
                    note => (note.X1, note.Y1, note.X2, note.Y2), null);
                ClipFrameRectangles(page.FreeTextAnnotations, firstFreeTextAnnotation, clipX, clipBottom, clipX + item.ClipWidth, clipBottom + clipHeight,
                    note => (note.X1, note.Y1, note.X2, note.Y2), null);
                ClipFrameRectangles(page.HighlightAnnotations, firstHighlightAnnotation, clipX, clipBottom, clipX + item.ClipWidth, clipBottom + clipHeight,
                    note => (note.X1, note.Y1, note.X2, note.Y2), null);
                ClipFrameRectangles(page.FormFields, firstFormField, clipX, clipBottom, clipX + item.ClipWidth, clipBottom + clipHeight,
                    field => (field.X1, field.Y1, field.X2, field.Y2), null);
            }
            TransformCanvasPageImageBounds(page.Images, firstImage, toFrame);
            OfficeTransform toPage = toFrame.Then(_canvasEffectToPage);
            for (int index = firstBookmark; index < page.Bookmarks.Count; index++) {
                OfficePoint point = toPage.TransformPoint(new OfficePoint(page.Bookmarks[index].X, page.Bookmarks[index].Y));
                page.Bookmarks[index].X = point.X;
                page.Bookmarks[index].Y = point.Y;
            }
            for (int index = firstDestination; index < page.NamedDestinations.Count; index++) {
                OfficePoint point = toPage.TransformPoint(new OfficePoint(page.NamedDestinations[index].X, page.NamedDestinations[index].Y));
                page.NamedDestinations[index].X = point.X;
                page.NamedDestinations[index].Y = point.Y;
            }
            sb.Append("q\n");
            if (!item.ContentRunsOver)
                sb.Append(Format(clipX)).Append(' ').Append(Format(clipBottom)).Append(' ')
                    .Append(Format(item.ClipWidth)).Append(' ').Append(Format(clipHeight)).Append(" re W n\n");
            sb.Append("1 0 0 1 ").Append(Format(moveX)).Append(' ').Append(Format(shift)).Append(" cm\n")
                .Append(story.sb).Append("Q\n");
            pageDirty = true;

            static string Format(double value) => value.ToString("0.###", CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Drops regions wholly outside the frame. A link that is partly inside is trimmed to the visible
        /// part; other annotations and fields have a fixed appearance, so they stay only when wholly inside.
        /// </summary>
        private static void ClipFrameRectangles<T>(List<T> items, int start, double left, double bottom, double right, double top,
            Func<T, (double X1, double Y1, double X2, double Y2)> read, Action<T, (double X1, double Y1, double X2, double Y2)>? trim) {
            for (int index = items.Count - 1; index >= start; index--) {
                var (x1, y1, x2, y2) = read(items[index]);
                double minX = Math.Min(x1, x2), maxX = Math.Max(x1, x2), minY = Math.Min(y1, y2), maxY = Math.Max(y1, y2);
                double clippedLeft = Math.Max(minX, left), clippedRight = Math.Min(maxX, right);
                double clippedBottom = Math.Max(minY, bottom), clippedTop = Math.Min(maxY, top);
                bool inside = minX >= left - 0.001D && maxX <= right + 0.001D && minY >= bottom - 0.001D && maxY <= top + 0.001D;
                if (inside) continue;
                if (trim == null || clippedRight - clippedLeft <= 0.001D || clippedTop - clippedBottom <= 0.001D) {
                    items.RemoveAt(index);
                    continue;
                }
                trim(items[index], (clippedLeft, clippedBottom, clippedRight, clippedTop));
            }
        }
    }
}
