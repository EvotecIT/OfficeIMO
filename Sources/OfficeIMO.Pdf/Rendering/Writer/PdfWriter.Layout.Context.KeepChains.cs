namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>The lines of a paragraph in a keep chain, which every paragraph before it measures again.</summary>
        private sealed record KeepChainParagraph(List<double> Lines, List<double> Fits, double SpacingBefore, double SpacingAfter) {
            internal double Height { get; } = Lines.Sum();

            /// <summary>The lines that fit in the room, before widow and orphan control.</summary>
            internal int CountLines(double room) {
                double used = 0D;
                for (int index = 0; index < Lines.Count; index++) {
                    if (used + Fits[index] > room + .001D) return index;
                    used += Lines[index];
                }
                return Lines.Count;
            }
        }

        private static bool SplitsKeepChain(PdfParagraphStyle? style) =>
            style is { KeepWithNext: true } && style.KeepWithNextSplit != PdfKeepWithNextSplit.None;

        /// <summary>The paragraph before this one holds it, so the two were placed by where their group starts.</summary>
        private bool FollowsInKeepChain(IList<IPdfBlock> blocks, int blockIndex) =>
            GetPrecedingFlowBlock(blocks, blockIndex) is RichParagraphBlock previous && SplitsKeepChain(EffectiveParagraphStyle(previous));

        /// <summary>Whether a paragraph with this many lines in the frame can end there and go on in the next one.</summary>
        private static bool CanDivideAfter(PdfParagraphStyle style, int lineCount, int fitting) =>
            !style.KeepTogether && Math.Min(fitting, lineCount - Math.Max(1, ResolveMinimumWidowLines(style))) >= Math.Max(1, ResolveMinimumOrphanLines(style));

        /// <summary>
        /// The height the paragraphs after <paramref name="startIndex"/> need at the current position when one of them may divide the
        /// group: up to where it divides, or past the end of the frame when it has to move. Null when the whole group counts.
        /// </summary>
        private double? MeasureDividedKeepChain(IList<IPdfBlock> blocks, int startIndex, double frameX, double frameWidth, double fontSize, KeepLookahead lookahead) {
            if (HasPictureExclusions || HasFloatingTables) return null;
            double savedY = y, startY = y, bottom = FootnoteBodyBottom;
            double? divided = null;
            bool splits = false;
            try {
                foreach (IPdfBlock block in EnumerateFollowingKeepBlocks(blocks, startIndex)) {
                    if (IsNonVisualFlowMarker(block)) continue;
                    PdfParagraphStyle? style = block is RichParagraphBlock candidate ? EffectiveParagraphStyle(candidate) : null;
                    if (HasParagraphPictures(style) || block is TableBlock { Style.Position: not null }) return null;
                    if (SplitsKeepChain(style)) {
                        splits = true;
                        KeepChainParagraph paragraph = MeasureKeepChainParagraph((RichParagraphBlock)block, style!, frameX, frameWidth, fontSize, lookahead);
                        y -= ResolveTopLevelSpacingBefore(paragraph.SpacingBefore);
                        int fitting = paragraph.CountLines(y - bottom);
                        bool divides = CanDivideAfter(style!, paragraph.Lines.Count, fitting);
                        if (fitting < paragraph.Lines.Count) {
                            if (divides) return startY - y + paragraph.Lines.Take(fitting).Sum();
                            return divided ?? startY - y + Math.Max(paragraph.Lines.Take(fitting + 1).Sum(), y - bottom + .01D);
                        }
                        if (divides && style!.KeepWithNextSplit == PdfKeepWithNextSplit.LastLines) divided = startY - y + paragraph.Height;
                        y -= paragraph.Height + paragraph.SpacingAfter;
                        continue;
                    }
                    bool keeps = KeepsWithNext(block);
                    if (!splits && !keeps) return null;
                    double? height = keeps ? MeasureWholeBlockHeight(block, frameX, frameWidth, fontSize)
                        : MeasureNextBlockFirstVisualHeight(block, frameX, frameWidth, fontSize, allowTableFragments: StartsWithTableRowFragment(block));
                    if (height == null) return null;
                    if (y - height.Value < bottom - .001D) return splits ? divided ?? startY - y + height.Value : null;
                    if (!keeps) return null;
                    y -= height.Value;
                }
                return null;
            } finally {
                y = savedY;
            }
        }

        private KeepChainParagraph MeasureKeepChainParagraph(RichParagraphBlock paragraph, PdfParagraphStyle style, double frameX, double frameWidth,
            double fontSize, KeepLookahead lookahead) {
            var key = (paragraph, frameX, frameWidth, currentOpts);
            if (lookahead.Divisible.TryGetValue(key, out KeepChainParagraph? measured)) return measured;
            double size = style.FontSize?.ToPoints() ?? fontSize;
            double leading = GetParagraphLeading(style, size);
            var frame = GetParagraphTextFrame(style, frameX, frameWidth);
            var (lines, heights) = WrapRichRunsCoreWithFirstLineOrigin(paragraph.Runs, frame.Width, size, ChooseNormal(currentOpts.DefaultFont), leading,
                frame.FirstLineWidth, frame.Width - frame.FirstLineWidth, GetParagraphTabStopWidth(style), currentOpts, GetParagraphTabStops(style, frameWidth),
                lineSpacing: style.LayoutLineSpacing, textWhitespaceMode: style.TextWhitespaceMode,
                wordJustificationMode: style.WordCompressionMode(paragraph.Alignment), cancellationToken: cancellationToken);
            measured = new KeepChainParagraph(heights, GetLineFitHeights(lines, heights), GetParagraphSpacingBefore(style), GetParagraphSpacingAfter(style, leading));
            lookahead.Divisible[key] = measured;
            return measured;
        }

        private List<double> GetLineFitHeights(List<List<RichSeg>> lines, List<double> heights) =>
            lines.Select((line, index) => GetTextLineFitHeight(line, heights[index], index == lines.Count - 1)).ToList();

        /// <summary>Leaves the last lines of a paragraph to the next frame when what it keeps with cannot start in this one.</summary>
        private void ReserveDividedKeepNextTail(PdfParagraphStyle? style, List<double> lineHeights, int lineIndex, double spacingBefore, double spacingAfter,
            double available, IList<IPdfBlock> blocks, int blockIndex, ref int take, ref double heightSum) {
            if (!SplitsKeepChain(style) || style!.KeepWithNextSplit != PdfKeepWithNextSplit.LastLines || style.KeepTogether || !ReservesWholeKeepGroup() ||
                take == 0 || lineIndex + take != lineHeights.Count || blockIndex + 1 >= blocks.Count) return;
            int tail = Math.Max(1, ResolveMinimumWidowLines(style));
            if (take - tail < (lineIndex == 0 ? Math.Max(1, ResolveMinimumOrphanLines(style)) : 1)) return;
            double height = heightSum + spacingAfter;
            double next = MeasureKeepWithNextChainHeight(blocks, blockIndex + 1, currentOpts.MarginLeft.ToPoints(), width,
                currentOpts.DefaultFontSize.ToPoints(), spacingBefore + height);
            if (next <= .001D || height + next <= available + .001D) return;
            take -= tail;
            heightSum = lineHeights.Skip(lineIndex).Take(take).Sum();
        }
    }
}
