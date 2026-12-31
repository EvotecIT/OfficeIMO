namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>The height of the line that holds the anchor of each picture that would run past the text area where it is set.</summary>
        private readonly Dictionary<PictureAnchorKey, double> pictureLineHeights = new();

        /// <summary>Balanced columns end where their text does, but a picture has the height of the page's text area.</summary>
        private double PictureAreaBottom => ((columnBalanceMeasurementScope ?? activeColumnFlow)?.ParentOptions ?? currentOpts).MarginBottom.ToPoints();

        /// <summary>
        /// Since Word 2013 layout, a body picture that text wraps around stays in the height of the text area. One that would run
        /// past its end is raised at most to the end of the line it is anchored to. Where that is not enough, the line goes to the
        /// next page and takes the picture along; at the top of a page, nothing follows the line there.
        /// </summary>
        private bool KeepsPictureInTextArea(PdfCanvasAnchoredImageItem item) => item.Exclusion != null && item.Position.ParagraphY &&
            !isRunningContent && pictureStory == "Body" && paragraphCanvasLeft == null && !currentOpts.UsesWord2010PictureLayout;

        /// <summary>The pictures of a paragraph that run past the text area before they are raised.</summary>
        private List<PdfCanvasAnchoredImageItem>? GetPicturesPastTextArea(PdfCanvasBlock? canvas, double lineTop, double spaceBefore) {
            List<PdfCanvasAnchoredImageItem>? low = null;
            if (canvas == null) return low;
            foreach (PdfCanvasItem candidate in canvas.Items) {
                if (candidate is not PdfCanvasAnchoredImageItem item || !KeepsPictureInTextArea(item)) continue;
                (_, double down, _, double height) = GetAnchoredItemBox(item);
                double top = lineTop + (item.Position.FirstLineY ? 0D : GetParagraphCanvasSpaceAbove(canvas, lineTop, spaceBefore)) - item.Position.Y - down;
                if (top - height < PictureAreaBottom) (low ??= new()).Add(item);
            }
            return low;
        }

        /// <summary>The room below the start of its line that a paragraph's pictures need, when the page has less than that.</summary>
        private double GetDepthOfPicturesPastTextArea(PdfCanvasBlock? canvas, double lineTop) {
            double depth = 0D;
            if (canvas == null || pictureLineHeights.Count == 0) return depth;
            foreach (PdfCanvasItem candidate in canvas.Items) {
                if (candidate is PdfCanvasAnchoredImageItem item && KeepsPictureInTextArea(item) &&
                    pictureAnchors.Working.TryGetValue(GetPictureAnchorKey(item), out PictureAnchorPlacement? picture) && picture.Page == PicturePage &&
                    picture.Top - picture.Height < PictureAreaBottom - .01D)
                    depth = Math.Max(depth, lineTop - picture.Top + picture.Height);
            }
            return depth;
        }

        private bool HasPicturePastTextArea(PdfCanvasBlock? canvas) => GetDepthOfPicturesPastTextArea(canvas, y) > 0D;

        /// <summary>Ends the page below the line of a picture that runs past the text area. The panels around the line close at it.</summary>
        private void EndPageBelowPictureLine() {
            double bottom = y;
            for (int index = activeContainerScopes.Count - 1; index >= 0; index--) {
                activeContainerScopes[index].TextBottom = bottom;
                bottom -= activeContainerScopes[index].Style.BottomPadding;
            }
            y = Math.Min(y, FootnoteBodyBottom);
        }

        /// <summary>Whether a column of the page can hold the pictures. Word looks no further on the page when none can.</summary>
        private bool FitsPictureColumn(PdfCanvasBlock? canvas) => activeColumnFlow == null ||
            GetDepthOfPicturesPastTextArea(canvas, y) <= GetMaximumBlockContinuationHeight() + .001D;

        /// <summary>After the line of a picture that no column can hold, the text goes on on the next page.</summary>
        private void SkipColumnsBesidePicture(PdfCanvasBlock? canvas) {
            if (activeColumnFlow is { } column && !FitsPictureColumn(canvas)) column.RequiresPhysicalContinuation = true;
        }

        private T WithoutPictures<T>(PdfCanvasBlock canvas, Func<T> layout) {
            HashSet<PictureAnchorKey>? previous = ignoredPictures;
            ignoredPictures = new HashSet<PictureAnchorKey>(canvas.Items.OfType<PdfCanvasAnchoredImageItem>().Select(GetPictureAnchorKey));
            try { return layout(); }
            finally { ignoredPictures = previous; }
        }
    }
}
