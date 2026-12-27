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

        private (IReadOnlyList<List<RichSeg>> Lines, IReadOnlyList<double> Heights)? paragraphCanvasLines;

        /// <summary>Paints a paragraph's drawings while its own lines are known, so that a drawing can stand beside the line holding its anchor.</summary>
        private void RenderParagraphCanvasBesideLines(IReadOnlyList<List<RichSeg>> lines, IReadOnlyList<double> heights, Action render) {
            var previous = paragraphCanvasLines;
            paragraphCanvasLines = (lines, heights);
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
            for (int line = 0; line < text.Lines.Count - 1; line++) {
                foreach (RichSeg segment in text.Lines[line]) {
                    if (segment.IsLabel) continue;
                    if (segment.InlineElement != null) character--;
                    else foreach (char value in segment.AuthoredText) if (!char.IsWhiteSpace(value) && !char.IsLowSurrogate(value)) character--;
                    if (segment.EndsWithHardBreak) character--;
                }
                if (character <= 0) break;
                depth += text.Heights[line];
            }
            return depth;
        }

        /// <summary>
        /// Paints the bottom borders of the cell paragraphs that end in these lines, and the drawings anchored to those that
        /// start in them. Like Word, the drawings are placed from the paragraph's top and the edge of the cell's content, and take no room in the row.
        /// </summary>
        private void RenderTableCellParagraphDrawings(TableCellTextLayout lines, int startLine, int lineCount, double left, double width, double top,
            TableCellContentFrame? ruleClip) {
            if (lines.ParagraphRanges is not { } ranges) return;
            double LineTop(int line) => top - (startLine == 0 ? lines.TopSpacing : 0D) - (lines.LineHeightPrefix[line] - lines.LineHeightPrefix[startLine]);
            foreach (TableCellParagraphRange range in ranges) {
                int lastLine = range.StartLine + range.LineCount - 1;
                if (range.Paragraph.BottomRule is { } rule && lastLine >= startLine && lastLine < startLine + Math.Max(1, lineCount)) {
                    if (ruleClip is { } clip) BeginRoundedClip(sb, clip.Left, clip.Top - clip.Height, clip.Width, clip.Height, 0D, false, false, false, false);
                    RenderTableCellParagraphRule(rule, left, width, range.Paragraph.LeftIndent, range.Paragraph.FirstLineIndent, range.Paragraph.RightIndent,
                        range.Paragraph.IndentsFromRight, LineTop(lastLine) - lines.LineBoxHeights[lastLine]);
                    if (ruleClip.HasValue) EndRoundedClip(sb);
                }
                if (range.Paragraph.AnchoredCanvas is not { } canvas || range.StartLine < startLine || range.StartLine >= startLine + Math.Max(1, lineCount)) continue;
                double? previous = paragraphCanvasLeft;
                paragraphCanvasLeft = left;
                // The paragraph's lines on this page: the cell can go on to the next one.
                int count = Math.Min(range.LineCount, startLine + Math.Max(1, lineCount) - range.StartLine);
                try {
                    RenderParagraphCanvasBesideLines(lines.Lines.Skip(range.StartLine).Take(count).ToArray(),
                        lines.LineHeights.Skip(range.StartLine).Take(count).ToArray(),
                        () => RenderParagraphCanvas(canvas, LineTop(range.StartLine), range.Paragraph.SpacingBefore.ToPoints()));
                }
                finally { paragraphCanvasLeft = previous; }
            }
        }

        /// <summary>Paints the color behind the cell paragraphs in these lines. Neighbours of one color leave no gap between them.</summary>
        private void RenderTableCellParagraphBackgrounds(TableCellTextLayout lines, int startLine, int lineCount, double left, double width, double top,
            TableCellContentFrame? clip) {
            if (lines.ParagraphRanges is not { } ranges || !ranges.Any(static range => range.Paragraph.Background.HasValue)) return;
            if (clip is { } frame) BeginRoundedClip(sb, frame.Left, frame.Top - frame.Height, frame.Width, frame.Height, 0D, false, false, false, false);
            double LineTop(int line) => top - (startLine == 0 ? lines.TopSpacing : 0D) - (lines.LineHeightPrefix[line] - lines.LineHeightPrefix[startLine]);
            for (int index = 0; index < ranges.Count; index++) {
                TableCellParagraphRange range = ranges[index];
                int first = Math.Max(range.StartLine, startLine), last = Math.Min(range.StartLine + range.LineCount, startLine + lineCount) - 1;
                if (range.Paragraph.Background is not { } fill || last < first) continue;
                bool joined = last == range.StartLine + range.LineCount - 1 && last + 1 < startLine + lineCount && index + 1 < ranges.Count &&
                    ranges[index + 1].Paragraph is { } next && next.Background?.Color == fill.Color && next.LeftIndent.ToPoints() == range.Paragraph.LeftIndent.ToPoints() &&
                    next.RightIndent.ToPoints() == range.Paragraph.RightIndent.ToPoints();
                RenderTableCellParagraphBackground(fill, left, width, range.Paragraph.LeftIndent, range.Paragraph.FirstLineIndent, range.Paragraph.RightIndent,
                    range.Paragraph.IndentsFromRight, LineTop(first), joined ? LineTop(last + 1) : LineTop(last) - lines.LineBoxHeights[last]);
            }
            if (clip.HasValue) EndRoundedClip(sb);
        }

        private void RenderTableCellParagraphBackground(PdfTableCellParagraphFill fill, double frameLeft, double frameWidth, OfficeLength indentStart,
            OfficeLength firstLineIndent, OfficeLength indentEnd, bool indentsFromRight, double top, double bottom) {
            double start = indentStart.ToPoints() + Math.Min(0D, firstLineIndent.ToPoints()) - fill.Hanging, end = indentEnd.ToPoints();
            double left = frameLeft + (indentsFromRight ? end : start), right = frameLeft + frameWidth - (indentsFromRight ? start : end);
            if (right > left && top > bottom) DrawRowFill(sb, fill.Color, left, bottom, right - left, top - bottom, emitGeneratedStructure);
        }

        // The start of a right-to-left paragraph is on the right.
        private void RenderTableCellParagraphRule(PdfTableCellParagraphRule rule, double frameLeft, double frameWidth, OfficeLength indentStart,
            OfficeLength firstLineIndent, OfficeLength indentEnd, bool indentsFromRight, double textBottom) {
            double start = indentStart.ToPoints() + Math.Min(0D, firstLineIndent.ToPoints()) - rule.Hanging - rule.SideOutset, end = indentEnd.ToPoints() - rule.SideOutset;
            double left = frameLeft + (indentsFromRight ? end : start), right = frameLeft + frameWidth - (indentsFromRight ? start : end);
            double y = textBottom - rule.Space;
            if (right <= left) return;
            for (int index = 0; index < rule.Strokes.Count; index++) {
                double stroke = rule.Strokes[index];
                // Every second one is the gap between two strokes.
                if (index % 2 == 0) DrawHLine(sb, rule.Color, stroke, left, right, y - stroke / 2D, emitGeneratedStructure);
                y -= stroke;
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
