namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>
        /// The wrapped drawings of a paragraph that runs over several pages. Like Word, each goes on the page of the line that
        /// holds its anchor, measured from the top of the paragraph's part there, and only the lines of that page wrap around it.
        /// </summary>
        private sealed class ParagraphPictures {
            private readonly PdfCanvasBlock canvas;
            internal ParagraphPictures(PdfCanvasBlock canvas) { this.canvas = canvas; }
            /// <summary>The drawings that wait for a later page.</summary>
            internal PdfCanvasAnchoredImageItem[] Later { get; private set; } = Array.Empty<PdfCanvasAnchoredImageItem>();
            /// <summary>The wrapped drawings of the page in use that are not painted yet.</summary>
            internal HashSet<PdfCanvasItem> Here { get; } = new();
            internal IEnumerable<PdfCanvasAnchoredImageItem> All => canvas.Items.OfType<PdfCanvasAnchoredImageItem>();
            /// <summary>The drawings that are not painted yet, on the page in use or a later one.</summary>
            internal PdfCanvasAnchoredImageItem[] Open => All.Where(item => Here.Contains(item) || Later.Contains(item)).ToArray();

            /// <summary>Divides the drawings that are not placed yet and returns those for the page in use, with the other drawings at the paragraph's start.</summary>
            internal PdfCanvasBlock? Place(IReadOnlyCollection<PdfCanvasAnchoredImageItem> open, Func<PdfCanvasAnchoredImageItem, bool> isLater, bool start) {
                Later = open.Where(isLater).ToArray();
                Here.Clear();
                Here.UnionWith(open.Except(Later));
                PdfCanvasItem[] items = canvas.Items.Where(item => item is PdfCanvasAnchoredImageItem ? Here.Contains(item) : start).ToArray();
                return items.Length == 0 ? null : new PdfCanvasBlock(items) { SpaceAbove = start ? canvas.SpaceAbove : 0D };
            }
        }

        /// <summary>
        /// Counts the characters of the lines that fit on the page in use when none of these drawings is there. Null when all of
        /// the lines fit.
        /// </summary>
        private int? CountCharactersOnPage(RichParagraphBlock paragraph, PdfParagraphStyle style, IReadOnlyCollection<PdfCanvasAnchoredImageItem> drawings,
            double left, double frameWidth, double size, double top) {
            PdfParagraphStyle plainStyle = style.Clone();
            plainStyle.AnchoredCanvas = null;
            var plain = new RichParagraphBlock(paragraph.Runs, paragraph, plainStyle);
            var pageStarts = HasFloatingTables ? new HashSet<int>() : null;
            (List<List<RichSeg>> lines, List<double> heights) = WithoutPictures(new PdfCanvasBlock(drawings.ToArray()),
                () => WrapPictureParagraph(plain, left, frameWidth, size, top, pageStarts));
            return CountCharactersOnPage(lines, heights, 0, style, top, pageStarts);
        }

        /// <summary>The same for lines that are made already, from the first one that goes on the page in use.</summary>
        private int? CountCharactersOnPage(List<List<RichSeg>> lines, List<double> heights, int first, PdfParagraphStyle style, double top, HashSet<int>? pageStarts = null) {
            double bottom = FootnoteBodyBottom, used = 0D;
            bool notes = HasPageFootnotes;
            int take = 0;
            for (int line = first; line < lines.Count && pageStarts?.Contains(line) != true; line++, take++) {
                double fitHeight = notes && !currentOpts.LineSpaceMayRunIntoFootnotes ? heights[line]
                    : GetTextLineFitHeight(lines[line], heights[line], line == lines.Count - 1, ((RichLine)lines[line]).FragmentTopGap);
                if (used + fitHeight > top - bottom) break;
                // The note of a line takes room from the lines below it. A line without room for its note goes on the next page with it.
                if (HasUnscheduledFootnote(lines[line])) {
                    if (!TryReserveFootnotes(lines.Skip(first).Take(take + 1).SelectMany(item => item), top - used - heights[line], commit: false,
                        out double noteHeight, mayLeaveNotes: false)) break;
                    bottom = Math.Max(bottom, currentOpts.MarginBottom.ToPoints() + noteHeight);
                    notes = true;
                }
                used += heights[line];
            }
            if (first + take == lines.Count) return null;
            bool startsPage = top >= GetCurrentFramePageStartY() - .001D;
            if (TryApplyWidowControl(style, lines.Count, first, ref take, ref used, heights, !startsPage)) take = 0;
            return lines.GetRange(first, Math.Max(startsPage ? 1 : 0, take)).Sum(CountLineCharacters);
        }

        /// <summary>Takes back the place that a drawing had on the page in use, when it goes on a later one.</summary>
        private void ReleasePictures(IEnumerable<PdfCanvasAnchoredImageItem> drawings) {
            foreach (PdfCanvasAnchoredImageItem drawing in drawings) {
                PictureAnchorKey key = GetPictureAnchorKey(drawing);
                if (pictureAnchors.Working.TryGetValue(key, out PictureAnchorPlacement? placement) && placement.Page == PicturePage) pictureAnchors.Working.Remove(key);
            }
        }
    }
}
