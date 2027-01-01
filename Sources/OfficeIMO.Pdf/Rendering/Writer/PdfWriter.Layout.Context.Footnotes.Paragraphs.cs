namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private void AppendFootnoteParagraph(RichParagraphBlock paragraph, PdfParagraphStyle? style,
            double frameX, double frameWidth, FootnotePanel[] panels, List<FootnoteUnit> units) {
            double size = style?.FontSize?.ToPoints() ?? currentOpts.DefaultFontSize.ToPoints();
            double leading = GetParagraphLeading(style, size);
            var frame = GetParagraphTextFrame(style, frameX, frameWidth);
            // The lines of a cell that does not wrap are still placed in the width of the cell.
            var wrapFrame = orderedCellNoWrapWidth is { } noWrapWidth ? GetParagraphTextFrame(style, frameX, noWrapWidth) : frame;
            IReadOnlyList<PdfTextRun> runs = style?.FitsCellWidth == true
                ? FitTableCellParagraphText(paragraph.Runs, frame.FirstLineWidth, frame.Width, ChooseNormal(currentOpts.DefaultFont), size, currentOpts) : paragraph.Runs;
            double lineDepth = 0D, drawingRise = 0D;
            if (orderedCellFloats is { } floats) {
                lineDepth = floats.MeasureDepth(units) + GetParagraphSpacingBefore(style);
                drawingRise = floats.Exclusions.Add(style?.AnchoredCanvas, GetParagraphSpacingBefore(style), floats.Index++, lineDepth);
            }
            var wrapped = WrapRichRunsCoreWithFirstLineOrigin(runs, wrapFrame.Width, size, ChooseNormal(currentOpts.DefaultFont), leading,
                wrapFrame.FirstLineWidth, wrapFrame.Width - wrapFrame.FirstLineWidth, GetParagraphTabStopWidth(style), currentOpts,
                GetParagraphTabStops(style, frameWidth), rowLayout: orderedCellNoWrapWidth.HasValue ? null : orderedCellFloats?.Exclusions.CreateRowLayout(frame, lineDepth), lineSpacing: style?.LayoutLineSpacing, textWhitespaceMode: style?.TextWhitespaceMode,
                inlineRuleWidth: frame.Width, firstLineInlineRuleWidth: frame.FirstLineWidth, wordJustificationMode: style?.WordCompressionMode(paragraph.Alignment), cancellationToken: cancellationToken);
            // A drawing is painted with the line it is anchored to, so a paragraph without any text gets one that takes no room.
            if (wrapped.Lines.Count == 0 && style?.AnchoredCanvas != null) {
                wrapped.Lines.Add(new List<RichSeg>());
                wrapped.LineHeights.Add(0D);
            }
            var captured = new RichParagraphBlock(runs, paragraph, style);
            // Resolved for the whole paragraph so a fragment continued on the next page keeps its direction.
            BidiParagraphLine?[] bidiLevels = ResolveRichParagraphBidiLevels(wrapped.Lines, captured.ExplicitBidiLevel);
            for (int index = 0; index < wrapped.Lines.Count; index++) {
                if (units.Count >= MaximumTextLayoutLines) throw new InvalidDataException("Footnote flow exceeded the 100,000-fragment limit.");
                double advance = Math.Max(wrapped.LineHeights[index], GetRichLineFrameFitHeight(wrapped.Lines[index], wrapped.LineHeights[index]));
                if (wrapped.Lines[index] is RichLine barLine) barLine.BarLineHeight = advance;
                units.Add(new FootnoteUnit {
                    Block = captured, Line = wrapped.Lines[index],
                    Advance = advance,
                    Before = index == 0 ? GetParagraphSpacingBefore(style) : 0D, DrawingRise = drawingRise,
                    After = index == wrapped.Lines.Count - 1 ? GetParagraphSpacingAfter(style, leading) : 0D,
                    Size = size, Leading = leading, X = index == 0 ? frame.FirstLineX : frame.X,
                    Width = index == 0 ? frame.FirstLineWidth : frame.Width, BodyX = frame.X, BodyWidth = frame.Width,
                    ParagraphLine = index, ParagraphLines = wrapped.Lines.Count, ParagraphBidiLevels = bidiLevels,
                    MinimumOrphanLines = style == null ? 1 : Math.Max(1, ResolveMinimumOrphanLines(style)),
                    MinimumWidowLines = style == null ? 1 : Math.Max(1, ResolveMinimumWidowLines(style)),
                    KeepParagraphTogether = style?.KeepTogether == true, FrameX = frameX, FrameWidth = frameWidth, Panels = panels
                });
            }
        }

        // Paint one actual page fragment through the ordinary paragraph owner.
        // Its start remains the clip boundary for later exact-height picture
        // lines, and a continued fragment receives a fresh start on its page.
        private void PaintFootnoteParagraphFragment(IReadOnlyList<FootnoteUnit> units, int start, int count, ref double top, double? originX = null, int? structureParent = null, string structureType = "Note") {
            FootnoteUnit first = units[start];
            FootnoteUnit last = units[start + count - 1];
            var paragraph = (RichParagraphBlock)first.Block!;
            var lines = new List<List<RichSeg>>(count);
            var heights = new List<double>(count);
            double advance = 0D;
            for (int index = start; index < start + count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                lines.Add(units[index].Line!);
                heights.Add(units[index].Advance);
                advance += units[index].Advance;
            }
            if (first.ParagraphLine == 0 && orderedCellCanvases != null && EffectiveParagraphStyle(paragraph)?.AnchoredCanvas is { } canvas)
                orderedCellCanvases.Add((canvas, (originX ?? currentOpts.MarginLeft.ToPoints()) + first.FrameX, top - first.Before, first.Before, first.DrawingRise, lines, heights));
            top -= first.Before;
            PdfParagraphStyle? framed = paragraph.Style is { CellFrame: not null } ? paragraph.Style : null;
            if (framed != null) PaintCellParagraphShading(CreateCellParagraphFrameBox(framed.CellFrame!, first, last, framed, originX, top, top - advance), orderedCellShadingClip);
            int? markedContentId = RegisterTextStructureElement(structureType, structureParent);
            if (first.List != null && first.ListItem != null && first.ParagraphLine == 0) PaintFootnoteListMarker(first, top, originX);
            MarkRichFonts(paragraph.Runs);
            bool firstLineFrame = first.ParagraphLine == 0;
            WriteRichParagraph(sb, paragraph, lines, heights, currentOpts,
                FirstTextBaselineFromTop(ChooseNormal(currentOpts.DefaultFont), first.Size, top), first.Size, first.Leading,
                currentPage!.Annotations, (originX ?? currentOpts.MarginLeft.ToPoints()) + first.BodyX, first.BodyWidth,
                firstLineXOverride: firstLineFrame ? (originX ?? currentOpts.MarginLeft.ToPoints()) + first.X : null,
                firstLineWidthOverride: firstLineFrame ? first.Width : null,
                structureType: structureType, markedContentId: markedContentId, structurePage: currentPage,
                hasFollowingParagraphLines: last.ParagraphLine + 1 < last.ParagraphLines, paragraphSpacingAfter: last.After,
                paragraphSpacingBefore: first.Before, suppressInlineAccessibility: _suppressCanvasAccessibilityWrappers,
                paragraphBidiLevels: first.ParagraphBidiLevels == null ? (IReadOnlyList<BidiParagraphLine?>?)null : new ArraySegment<BidiParagraphLine?>(first.ParagraphBidiLevels, first.ParagraphLine, count));
            pageDirty = true;
            if (framed != null) {
                // Side borders can lie outside the cell, so they are painted after its clip ends.
                CellParagraphFrameBox box = CreateCellParagraphFrameBox(framed.CellFrame!, first, last, framed, originX, top, top - advance);
                if (orderedCellBorders != null) orderedCellBorders.Add(box);
                else PaintCellParagraphBorders(box);
            }
            top -= advance + last.After;
        }
    }
}
