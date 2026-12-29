namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// Body pictures whose wrapped text pushes their own paragraph to the next page. Without the picture the text above
    /// leaves room for the paragraph again, so the passes would take turns. Word settles on the next page: the paragraph
    /// starts it and takes the picture along, and the text before it keeps its full width.
    /// </summary>
    private sealed class PushedPictureAnchors {
        private readonly Dictionary<PictureAnchorKey, (int Earlier, int Last)> pages = new();
        private readonly Dictionary<PictureAnchorKey, int> pushed = new();

        internal bool IsEmpty => pushed.Count == 0;

        internal void Observe(IReadOnlyDictionary<PictureAnchorKey, PictureAnchorPlacement> observed) {
            foreach (PictureAnchorPlacement picture in observed.Values) {
                if (picture.Key.StoryPage != 0 || picture.Exclusion == null) continue;
                pages.TryGetValue(picture.Key, out var known);
                // It went to a later page once its text wrapped there, and came back when the text did not.
                if (known.Earlier == picture.Page && known.Last > picture.Page && !pushed.ContainsKey(picture.Key)) pushed.Add(picture.Key, known.Last);
                pages[picture.Key] = (known.Last, picture.Page);
            }
        }

        internal bool StartsLaterPage(PictureAnchorKey key, int page) => pushed.TryGetValue(key, out int later) && page < later;
    }

    private sealed partial class LayoutContext {
        internal PushedPictureAnchors? PushedPictures { get; init; }

        /// <summary>Starts the next page for a paragraph that its own picture pushes there.</summary>
        private void AdvanceForPushedPictures(IPdfBlock block) {
            if (PushedPictures is not { IsEmpty: false } pushedPictures || isRunningContent || activeColumnFlow != null ||
                block is not RichParagraphBlock paragraph || EffectiveParagraphStyle(paragraph)?.AnchoredCanvas is not { } canvas ||
                !HasCurrentPageBodyContent() ||
                !canvas.Items.OfType<PdfCanvasAnchoredImageItem>().Any(item => pushedPictures.StartsLaterPage(GetPictureAnchorKey(item), PicturePage))) return;
            NewPage();
        }

        /// <summary>Pictures that a measurement leaves out, or an empty set while it compares the two.</summary>
        private HashSet<PictureAnchorKey>? ignoredPictures;

        /// <summary>
        /// A wrapped picture can reach above its own paragraph, onto content that is already in place. Word keeps such a
        /// picture where its paragraph stood without it and moves that content beside or below the picture. This notes how
        /// far the picture moves the block at the current flow position, so its anchor can leave that distance out.
        /// </summary>
        private void RecordPictureDisplacement(IPdfBlock block, double frameX, double frameWidth, double fontSize) {
            if (ignoredPictures != null || pictureAnchors.Previous is not { Count: > 0 } previous ||
                block is not (RichParagraphBlock or HeadingBlock or TableBlock or ContainerBlock { FrameTable: not null } or SpacerBlock { IsEmptyLine: true })) return;
            // The table's own frame has already noted the distance.
            if (block is TableBlock framed && tableFrameScopes.ContainsKey(framed)) return;
            PictureAnchorPlacement[] pending = CurrentPictureExclusions().Where(picture => picture.ParagraphY && IsOwnStory(picture) &&
                previous.TryGetValue(picture.Key, out PictureAnchorPlacement? before) &&
                ReferenceEquals(pictureAnchors.Working[picture.Key], before)).ToArray();
            if (pending.Length == 0) return;
            PdfCanvasBlock? own = block is RichParagraphBlock paragraph ? EffectiveParagraphStyle(paragraph)?.AnchoredCanvas
                : block is HeadingBlock heading ? ResolveHeadingStyle(heading, currentOpts)?.AnchoredCanvas : null;
            if (own != null) {
                var ownKeys = new HashSet<PictureAnchorKey>(own.Items.OfType<PdfCanvasAnchoredImageItem>().Select(GetPictureAnchorKey));
                pending = pending.Where(picture => !ownKeys.Contains(picture.Key)).ToArray();
                if (pending.Length == 0) return;
            }
            IPdfBlock[] sequence = { block };
            double? displaced, undisturbed;
            try {
                ignoredPictures = new HashSet<PictureAnchorKey>();
                displaced = MeasureBlockSequence(sequence, frameX, frameWidth, fontSize);
                if (displaced == null) return;
                ignoredPictures = new HashSet<PictureAnchorKey>(pending.Select(picture => picture.Key));
                undisturbed = MeasureBlockSequence(sequence, frameX, frameWidth, fontSize);
            } finally {
                ignoredPictures = null;
            }
            if (!(displaced - undisturbed > .001D)) return;
            double distance = displaced.Value - undisturbed!.Value;
            foreach (PictureAnchorPlacement picture in pending) {
                TextExclusionBounds bounds = GetPictureTextExclusion(picture);
                if (bounds.Top <= y - displaced.Value || bounds.Bottom >= y) continue;
                double earlier = pictureAnchors.Displacements.TryGetValue(picture.Key, out var known) && known.Page == PicturePage ? known.Distance : 0D;
                pictureAnchors.Displacements[picture.Key] = (PicturePage, earlier + distance);
            }
        }

        /// <summary>
        /// Moves a table row clear of wrapped pictures, counting the rules along its outer edges. Current Word layout moves
        /// the rows that share its page together when a picture covers any of them; Word 2010 and earlier layout moves
        /// only the covered row and those after it.
        /// </summary>
        private double ClearTableRowsOfPictures(double left, double tableWidth, double[] rowHeights,
            (double[] Tops, double[] Bottoms) borderOutsets, double rowGap, int firstRow, double headers, double required, double bottom,
            double indent, bool startsFragment, Func<RichTextInterval, double> placeBeside) {
            double above = borderOutsets.Tops[firstRow];
            double height = headers;
            for (int row = firstRow; row < rowHeights.Length; row++) {
                height += rowHeights[row];
                bool isFirst = row == firstRow;
                if (!isFirst && (!startsFragment || currentOpts.UsesWord2010PictureLayout || y - height < bottom - .001D)) break;
                double top = y;
                y += above;
                double placed = ClearTableOfPictures(left, tableWidth, above + height + borderOutsets.Bottoms[row], above + required, bottom, indent, placeBeside);
                y = y >= top + above ? top : y - above;
                if (!isFirst && y < top && y - required < bottom - .001D) {
                    // No row fits below the picture, so the table breaks above it instead.
                    y = top;
                    break;
                }
                left = placed;
                height += GetTableRowGapAfter(row, rowHeights.Length, rowGap);
            }
            return left;
        }

        /// <summary>Lowers the measured flow position by as much as wrapped pictures move the table's rows.</summary>
        private void ClearMeasuredTableOfPictures(TableBlock table, double frameX, double frameWidth) {
            PdfTableStyle style = table.GetLayoutStyle(currentOpts);
            if (table.Rows.Count == 0 || style.Position != null || !HasPictureExclusions) return;
            PreparedTableGeometry geometry = PrepareTableGeometry(table, PreparePairedTableBorders(table, style), frameWidth);
            double[] heights = geometry.Rows.Heights;
            var outsets = MeasureTableCellBorderFlowOutsets(table, style);
            // The room beside a picture has to hold the indent too, as when the table is drawn.
            double indent = table.Alignment != OfficeAlignment.Left ? 0D : ResolveTableX(table.Alignment, geometry.Style, frameX, frameWidth, geometry.Width) -
                (activeColumnFlow?.FrameOptions ?? PageAnchorOptions).MarginLeft.ToPoints();
            double passed = 0D;
            for (int row = 0; row < heights.Length && y > FootnoteBodyBottom; row++) {
                ClearTableRowsOfPictures(0D, geometry.Width, heights, outsets, geometry.Gap, row, 0D, heights[row], FootnoteBodyBottom, indent,
                    startsFragment: row == 0, _ => 0D);
                double height = heights[row] + GetTableRowGapAfter(row, heights.Length, geometry.Gap);
                y -= height;
                passed += height;
            }
            y += passed;
        }
    }
}
