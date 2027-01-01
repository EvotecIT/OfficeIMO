namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private readonly List<(long ZOrder, string Content)> behindTextCanvases = new();
        private readonly List<(long ZOrder, string Content)> inFrontOfTextCanvases = new();
        private double? paragraphCanvasTop, paragraphCanvasLineTop, paragraphCanvasLeft;

        /// <summary>
        /// Paints the drawings of a paragraph whose first line starts at <paramref name="lineTop"/>. Beside a float that line can be
        /// below <paramref name="paragraphTop"/>, from which Word measures the drawings that are not placed from their line.
        /// </summary>
        private void RenderParagraphCanvas(PdfCanvasBlock canvas, double lineTop, double spaceBefore, double? paragraphTop = null) {
            var previous = (paragraphCanvasTop, paragraphCanvasLineTop, paragraphCanvasSpaceAbove);
            double top = paragraphTop ?? lineTop;
            (paragraphCanvasTop, paragraphCanvasLineTop, paragraphCanvasSpaceAbove) = (top, lineTop, GetParagraphCanvasSpaceAbove(canvas, top, spaceBefore));
            try { RenderCanvasItems(canvas.Items); }
            finally { (paragraphCanvasTop, paragraphCanvasLineTop, paragraphCanvasSpaceAbove) = previous; }
        }

        /// <summary>The space between the top a paragraph's drawings are measured from and its text. A frame drops the space at its own top.</summary>
        private double GetParagraphCanvasSpaceAbove(PdfCanvasBlock canvas, double top, double spaceBefore) {
            double space = spaceBefore + canvas.SpaceAbove, frameTop = GetCurrentFramePageStartY();
            return canvas.SpaceAbove > 0D && top <= frameTop ? Math.Min(space, frameTop - top) : space;
        }

        private (IReadOnlyList<List<RichSeg>> Lines, IReadOnlyList<double> Heights, int PaintedCharacters)? paragraphCanvasLines;

        /// <summary>Paints a paragraph's drawings while its own lines are known, so that a drawing can stand beside the line holding its anchor.</summary>
        private void RenderParagraphCanvasBesideLines(IReadOnlyList<List<RichSeg>> lines, IReadOnlyList<double> heights, Action render, int paintedCharacters = 0) {
            var previous = paragraphCanvasLines;
            paragraphCanvasLines = (lines, heights, paintedCharacters);
            try { render(); }
            finally { paragraphCanvasLines = previous; }
        }

        /// <summary>
        /// How far the line that holds this character lies below the paragraph's first line; a line on a later page counts as the
        /// last one here. Only what the paragraph itself holds counts, not its list marker, note numbers or added hyphens. A surrogate pair is one character.
        /// </summary>
        private double GetParagraphCanvasLineDepth(int character) {
            if (character <= 0 || paragraphCanvasLines is not { } text) return 0D;
            double depth = 0D;
            character -= text.PaintedCharacters;
            for (int line = 0; line < text.Lines.Count - 1; line++) {
                character -= CountLineCharacters(text.Lines[line]);
                if (character <= 0) break;
                depth += text.Heights[line];
            }
            return depth;
        }

        private static int CountLineCharacters(List<RichSeg> line) {
            int count = 0;
            foreach (RichSeg segment in line) {
                if (segment.IsLabel) continue;
                if (segment.InlineElement != null) count++;
                else foreach (char value in segment.AuthoredText) if (!char.IsWhiteSpace(value) && !char.IsLowSurrogate(value)) count++;
                if (segment.EndsWithHardBreak) count++;
            }
            return count;
        }

        /// <summary>
        /// The drawings of a paragraph whose anchors stand on these lines, where the paragraph continues on another page. Like
        /// Word, a floating drawing goes on the page of the line that holds its anchor. Null when there are none.
        /// </summary>
        private static PdfCanvasBlock? SelectParagraphCanvas(PdfCanvasBlock canvas, IReadOnlyList<List<RichSeg>> lines, bool first, bool last, ref int paintedCharacters,
            ParagraphPictures? pictures = null) {
            int before = paintedCharacters;
            if (!canvas.Items.Any(item => item.AnchorCharacter > 0)) return first ? canvas : null;
            int after = paintedCharacters += lines.Sum(CountLineCharacters);
            if (first && last) return canvas;
            // The lines already went around the wrapped drawings of their page, so those are painted with the first of them.
            PdfCanvasItem[] items = canvas.Items.Where(item => pictures != null && item is PdfCanvasAnchoredImageItem
                ? pictures.Here.Contains(item) || last && pictures.Later.Contains(item)
                : (first || item.AnchorCharacter > before) && (last || item.AnchorCharacter <= after)).ToArray();
            pictures?.Here.Clear();
            return items.Length == 0 ? null : items.Length == canvas.Items.Count ? canvas : new PdfCanvasBlock(items) { SpaceAbove = canvas.SpaceAbove };
        }

        /// <summary>
        /// Paints the drawings anchored to the cell paragraphs that start in these lines. Like Word, the drawings are placed from
        /// the paragraph's top and the edge of the cell's content, and take no room in the row.
        /// </summary>
        private void RenderTableCellParagraphDrawings(TableCellTextLayout lines, int startLine, int lineCount, double left, double top, double rowTop, CellAnchorArea area) {
            if (lines.ParagraphRanges is not { } ranges) return;
            foreach (TableCellParagraphRange range in ranges) {
                if (range.Paragraph.AnchoredCanvas is not { } canvas || range.StartLine < startLine || range.StartLine >= startLine + Math.Max(1, lineCount)) continue;
                var previous = (paragraphCanvasLeft, paragraphCanvasCell);
                (paragraphCanvasLeft, paragraphCanvasCell) = (left, new(area, top, rowTop, range.DrawingRise));
                // The paragraph's lines on this page: the cell can go on to the next one.
                int count = Math.Min(range.LineCount, startLine + Math.Max(1, lineCount) - range.StartLine);
                try {
                    RenderParagraphCanvasBesideLines(lines.Lines.Skip(range.StartLine).Take(count).ToArray(),
                        lines.LineHeights.Skip(range.StartLine).Take(count).ToArray(),
                        () => RenderParagraphCanvas(canvas, GetTableCellLineTop(lines, startLine, range.StartLine, top), range.Paragraph.SpacingBefore.ToPoints()));
                }
                finally { (paragraphCanvasLeft, paragraphCanvasCell) = previous; }
            }
        }

        private void RenderBehindTextCanvas(PdfCanvasBehindTextItem item) {
            int start = sb.Length;
            RenderCanvasItems(item.Items);
            CompleteTableShadows(start);
            string content = sb.ToString(start, sb.Length - start);
            sb.Length = start;
            behindTextCanvases.Add((item.ZOrder, content));
        }

        private void RenderInFrontOfTextCanvas(PdfCanvasInFrontOfTextItem item) {
            int start = sb.Length;
            RenderCanvasItems(item.Items);
            CompleteTableShadows(start);
            string content = sb.ToString(start, sb.Length - start);
            sb.Length = start;
            inFrontOfTextCanvases.Add((item.ZOrder, content));
        }

        /// <summary>
        /// A page's in-front canvases join its final foreground layer, above flow images. A foreground image that
        /// sits below one of them in z-order is drawn at its place among them, so a higher drawing stays on top.
        /// </summary>
        private void InterleaveForegroundImages(List<(long ZOrder, string Content)> layers) {
            long top = layers[layers.Count - 1].ZOrder;
            bool moved = false;
            foreach (PageImage image in currentPage!.Images) {
                if (!image.IsForeground || !string.IsNullOrEmpty(image.InlineDrawToken) || image.ForegroundZOrder >= top) continue;
                image.InlineDrawToken = AllocateInlineImageDrawToken(currentPage);
                layers.Add((image.ForegroundZOrder, image.InlineDrawToken));
                moved = true;
            }
            if (!moved) return;
            var ordered = layers.Select((layer, index) => (layer, index)).OrderBy(item => item.layer.ZOrder).ThenBy(item => item.index)
                .Select(item => item.layer).ToList();
            layers.Clear();
            layers.AddRange(ordered);
        }

        /// <summary>
        /// Places deferred behind-text paint under the story's content and in-front paint over it. For the body,
        /// <paramref name="orderWithForegroundImages"/> moves the in-front paint into the page's foreground layer.
        /// </summary>
        private void ApplyDeferredTextLayers(bool orderWithForegroundImages = false) {
            // Before the layers, because a shadow can become one of them.
            PaintInlineFrames();
            CompleteTableShadows();
            if (behindTextCanvases.Count > 0) {
                var behind = new System.Text.StringBuilder();
                foreach (var canvas in behindTextCanvases.OrderBy(item => item.ZOrder)) behind.Append(canvas.Content);
                sb.Insert(0, behind.ToString());
                behindTextCanvases.Clear();
            }
            if (inFrontOfTextCanvases.Count > 0) {
                var layers = inFrontOfTextCanvases.OrderBy(item => item.ZOrder).ToList();
                inFrontOfTextCanvases.Clear();
                if (orderWithForegroundImages && currentPage != null) {
                    InterleaveForegroundImages(layers);
                    var foreground = new System.Text.StringBuilder();
                    foreach (var canvas in layers) foreground.Append(canvas.Content);
                    currentPage.ForegroundContent = pageContents.Store(foreground.ToString());
                    return;
                }
                foreach (var canvas in layers) sb.Append(canvas.Content);
            }
        }
    }
}
