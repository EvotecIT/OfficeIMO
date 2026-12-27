namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>Word keeps the shading of a paragraph inside its cell, between the lines of a grid painted before it.</summary>
    private static TableCellContentFrame GetTableCellShadingClip(PdfTableStyle style, TableCellContentFrame cell) {
        double inset = style.BorderColor.HasValue ? style.BorderWidth.ToPoints() / 2D : 0D;
        return inset <= 0D ? cell : new TableCellContentFrame(cell.Left + inset, cell.Top - inset, cell.Width - 2D * inset, cell.Height - 2D * inset);
    }

    private sealed partial class LayoutContext {
        // The paragraph borders of the ordered cell being painted.
        private List<CellParagraphFrameBox>? orderedCellBorders;

        // Where the paragraphs of that cell can be shaded.
        private TableCellContentFrame? orderedCellShadingClip;

        /// <summary>
        /// Where one page's part of a cell paragraph has its shading and borders: from the text's own edges to
        /// <see cref="Above"/> and <see cref="Below"/> it, and without a top or bottom border that another part paints.
        /// </summary>
        private readonly record struct CellParagraphFrameBox(PdfTableCellParagraphFrame Frame, double Left, double Right,
            double TextTop, double TextBottom, double Above, double Below, bool First, bool Last) {
            internal PdfTableCellParagraphRule? TopRule => First ? Frame.Top : null;
            internal PdfTableCellParagraphRule? BottomRule => Last ? Frame.Bottom : null;
            internal double Top => TextTop + (TopRule?.Space ?? 0D) + Above;
            internal double Bottom => TextBottom - (BottomRule?.Space ?? 0D) - Below;
        }

        private static double GetTableCellLineTop(TableCellTextLayout lines, int startLine, int line, double top) =>
            top - (startLine == 0 ? lines.TopSpacing : 0D) - (lines.LineHeightPrefix[line] - lines.LineHeightPrefix[startLine]);

        private static CellParagraphFrameBox CreateCellParagraphFrameBox(PdfTableCellParagraphFrame frame, double frameLeft, double frameWidth,
            OfficeLength indentStart, OfficeLength firstLineIndent, OfficeLength indentEnd, bool indentsFromRight,
            double textTop, double textBottom, double spaceBefore, double spaceAfter, bool first, bool last) {
            double start = indentStart.ToPoints() + Math.Min(0D, firstLineIndent.ToPoints()) - frame.Hanging, end = indentEnd.ToPoints();
            // The start of a right-to-left paragraph is on the right.
            return new CellParagraphFrameBox(frame,
                frameLeft + (indentsFromRight ? end : start) - frame.SideOutset - (frame.Left?.Space ?? 0D),
                frameLeft + frameWidth - (indentsFromRight ? start : end) + frame.SideOutset + (frame.Right?.Space ?? 0D),
                textTop, textBottom,
                first && frame.JoinsPrevious ? Math.Max(0D, spaceBefore - frame.TopHeight) : 0D,
                last && frame.JoinsNext ? Math.Max(0D, spaceAfter - frame.BottomHeight) : 0D, first, last);
        }

        private CellParagraphFrameBox CreateCellParagraphFrameBox(PdfTableCellParagraphFrame frame, FootnoteUnit first, FootnoteUnit last,
            PdfParagraphStyle style, double? originX, double textTop, double textBottom) =>
            CreateCellParagraphFrameBox(first.ParagraphLine == 0 ? frame : frame with { Top = null }, (originX ?? currentOpts.MarginLeft.ToPoints()) + first.FrameX, first.FrameWidth,
                style.IndentStart, style.FirstLineIndent, style.IndentEnd, style.IndentsFromRight,
                textTop, textBottom, first.Before, last.After, first.ParagraphLine == 0, last.ParagraphLine + 1 == last.ParagraphLines);

        private static IEnumerable<CellParagraphFrameBox> GetTableCellParagraphFrames(TableCellTextLayout lines, int startLine, int lineCount,
            double left, double width, double top, double? cellBottom) {
            if (lines.ParagraphRanges is not { } ranges) yield break;
            int endLine = startLine + Math.Max(1, lineCount);
            foreach (TableCellParagraphRange range in ranges) {
                if (range.Paragraph.Frame is not { } frame) continue;
                int first = Math.Max(startLine, range.StartLine), last = Math.Min(endLine, range.StartLine + range.LineCount) - 1;
                if (last < first) continue;
                PdfTableCellParagraph paragraph = range.Paragraph;
                CellParagraphFrameBox box = CreateCellParagraphFrameBox(frame, left, width, paragraph.LeftIndent, paragraph.FirstLineIndent, paragraph.RightIndent,
                    paragraph.IndentsFromRight, GetTableCellLineTop(lines, startLine, first, top),
                    GetTableCellLineTop(lines, startLine, last, top) - lines.LineBoxHeights[last],
                    paragraph.SpacingBefore.ToPoints(), paragraph.SpacingAfter.ToPoints(),
                    first == range.StartLine, last == range.StartLine + range.LineCount - 1);
                yield return frame.IsTextFrame && box.Last && range.Equals(ranges[ranges.Count - 1]) && cellBottom is { } bottom
                    ? box with { Below = Math.Max(box.Below, box.TextBottom - frame.BottomHeight - bottom) } : box;
            }
        }

        private void RenderTableCellParagraphShading(TableCellTextLayout lines, int startLine, int lineCount, double left, double width, double top,
            double? cellBottom, TableCellContentFrame clip) {
            foreach (CellParagraphFrameBox box in GetTableCellParagraphFrames(lines, startLine, lineCount, left, width, top, cellBottom)) PaintCellParagraphShading(box, clip);
        }

        private void RenderTableCellParagraphBorders(TableCellTextLayout lines, int startLine, int lineCount, double left, double width, double top,
            double? cellBottom, TableCellContentFrame? clip) {
            foreach (CellParagraphFrameBox box in GetTableCellParagraphFrames(lines, startLine, lineCount, left, width, top, cellBottom)) PaintCellParagraphBorders(box, clip);
        }

        private void PaintCellParagraphShading(CellParagraphFrameBox box, TableCellContentFrame? clip) {
            if (box.Frame.Background is not { } background) return;
            double left = box.Left, right = box.Right, top = box.Top, bottom = box.Bottom;
            if (clip is { } cell) {
                if (!box.Frame.IsTextFrame) {
                    left = Math.Max(left, cell.Left);
                    right = Math.Min(right, cell.Left + cell.Width);
                }
                top = Math.Min(top, cell.Top);
                bottom = Math.Max(bottom, cell.Top - cell.Height);
            }
            if (right <= left || top <= bottom) return;
            pageDirty = true;
            DrawRowFill(sb, background, left, bottom, right - left, top - bottom, emitGeneratedStructure);
        }

        /// <summary>Paints the borders of a cell paragraph, which can lie outside the cell. A row of a fixed height cuts them where it ends.</summary>
        private void PaintCellParagraphBorders(CellParagraphFrameBox box, TableCellContentFrame? clip = null) {
            PdfTableCellParagraphFrame frame = box.Frame;
            PdfTableCellParagraphRule? top = box.TopRule, bottom = box.BottomRule;
            if (box.Right <= box.Left || top == null && bottom == null && frame.Left == null && frame.Right == null) return;
            double leftWidth = frame.Left?.Strokes.Sum() ?? 0D, rightWidth = frame.Right?.Strokes.Sum() ?? 0D;
            double left = box.Left - leftWidth, right = box.Right + rightWidth;
            double upper = box.Top + (top?.Strokes.Sum() ?? 0D), lower = box.Bottom - (bottom?.Strokes.Sum() ?? 0D);
            if (clip is { } cell) BeginRoundedClip(sb, left, cell.Top - cell.Height, right - left, cell.Height, 0D, false, false, false, false);
            pageDirty = true;
            if (top != null) PaintStrokes(top, upper, -1D, (at, stroke) => DrawHLine(sb, top.Color, stroke, left, right, at, emitGeneratedStructure));
            if (bottom != null) PaintStrokes(bottom, box.Bottom, -1D, (at, stroke) => DrawHLine(sb, bottom.Color, stroke, left, right, at, emitGeneratedStructure));
            if (frame.Left is { } before) PaintStrokes(before, left, 1D, (at, stroke) => DrawVLine(sb, before.Color, stroke, at, upper, lower, emitGeneratedStructure));
            if (frame.Right is { } after) PaintStrokes(after, box.Right, 1D, (at, stroke) => DrawVLine(sb, after.Color, stroke, at, upper, lower, emitGeneratedStructure));
            if (clip.HasValue) EndRoundedClip(sb);
        }

        // Every second one is the gap between two strokes.
        private static void PaintStrokes(PdfTableCellParagraphRule rule, double at, double direction, Action<double, double> paint) {
            for (int index = 0; index < rule.Strokes.Count; index++) {
                double stroke = rule.Strokes[index];
                if (index % 2 == 0) paint(at + direction * stroke / 2D, stroke);
                at += direction * stroke;
            }
        }
    }
}
