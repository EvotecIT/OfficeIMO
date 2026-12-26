namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private readonly record struct FlowTableCellTextFrame(TableCellContentFrame Content,
            int VisibleLineCount, double InnerWidth, double VerticalOffset,
            double VisibleTextHeight, double ContentTop, double FirstBaseline);

        /// <summary>Shares the exact admitted line and baseline calculation between table planning and painting.</summary>
        private FlowTableCellTextFrame PrepareFlowTableCellTextFrame(PdfTableStyle style, TableCellLayout cell,
            TableCellTextLayout lines, int rowIndex, int sourceStartLine, int requestedLineCount,
            double cellX, double cellTop, double cellWidth, double cellHeight, double rowSize,
            double rowLeading, bool rowUsesBold, double? verticalOffsetOverride = null) {
            int column = cell.Column;
            double padTop = GetTableCellPaddingTop(style, rowIndex, column);
            double padBottom = GetTableCellPaddingBottom(style, rowIndex, column);
            TableCellContentFrame content = GetTableCellContentFrame(cell, cellX, cellTop, cellWidth, cellHeight);
            double innerWidth = content.Width - GetTableCellPaddingLeft(style, rowIndex, column) -
                GetTableCellPaddingRight(style, rowIndex, column);
            double availableHeight = Math.Max(0D, content.Height - padTop - padBottom - (verticalOffsetOverride ?? 0D));
            int visibleCount = cell.TextRotation != 0 ? (sourceStartLine == 0 ? 1 : 0) :
                LimitTableCellLineCountToHeight(lines, sourceStartLine, requestedLineCount, rowLeading,
                    availableHeight, style.PreservesPartialLinesInRow(rowIndex));
            double verticalOffset = verticalOffsetOverride ?? 0D;
            double visibleTextHeight = 0D;
            if (visibleCount > 0) {
                visibleTextHeight = MeasureTableCellTextHeight(lines, sourceStartLine, visibleCount, rowLeading);
                double contentHeight = MeasureTableCellContentHeight(cell, lines, sourceStartLine,
                    visibleCount, rowLeading, innerWidth);
                bool isComplete = sourceStartLine == 0 && (visibleCount == lines.LineCount || cell.TextRotation != 0);
                double trailing = isComplete
                    ? GetTrailingLineSpacing(style, cell, lines, 0, visibleCount, rowLeading) : 0D;
                if (!verticalOffsetOverride.HasValue) {
                    // An anchored picture leaves the row as it is, but Word aligns it with the text as one block.
                    double anchoredHeight = 0D;
                    foreach (PdfTableCellImage image in cell.AnchoredImages)
                        anchoredHeight = Math.Max(anchoredHeight, image.Anchor!.Value.Bottom);
                    bool alignsPicture = anchoredHeight > contentHeight;
                    double alignedHeight = alignsPicture ? anchoredHeight : contentHeight;
                    double unused = Math.Max(0D, availableHeight - alignedHeight);
                    // Word aligns a cell within the fragment where its row starts; continued fragments start at the top.
                    OfficeTextVerticalAlignment alignment = sourceStartLine > 0 ? OfficeTextVerticalAlignment.Top
                        : GetTableCellVerticalAlignment(style, rowIndex, column, cell.ColumnSpan);
                    if (alignment == OfficeTextVerticalAlignment.Center) {
                        // Text that does not fit as a whole keeps its place at the top.
                        // Partial lines are kept in exact-height rows, so there every line can be visible without fitting.
                        bool fits = isComplete && (cell.TextRotation != 0 || !style.PreservesPartialLinesInRow(rowIndex) ||
                            contentHeight - trailing <= availableHeight + .001D);
                        if (fits || style.CentersCompleteLineBoxes)
                            verticalOffset = alignsPicture ? unused / 2D
                                : GetCenteredTableCellOffset(availableHeight, contentHeight, trailing);
                    }
                    else if (alignment == OfficeTextVerticalAlignment.Bottom) verticalOffset = unused;
                } else if (trailing > verticalOffset && Math.Abs(availableHeight - contentHeight) <= .001D &&
                    GetTableCellVerticalAlignment(style, rowIndex, column, cell.ColumnSpan) == OfficeTextVerticalAlignment.Center) {
                    // A merged cell reserves complete lines, so when they fill it the offset it was given is
                    // too small to center the text. The spacing below the last line has room for the rest.
                    verticalOffset += (trailing - verticalOffset) / 2D;
                }
            }
            double contentTop = content.Top - padTop - verticalOffset;
            double baseline = contentTop - (sourceStartLine == 0 ? lines.TopSpacing : 0D) -
                GetAscenderForOptions(GetTableRowFont(currentOpts, rowUsesBold), rowSize, currentOpts) + style.RowBaselineOffset.ToPoints();
            return new FlowTableCellTextFrame(content, visibleCount, innerWidth, verticalOffset,
                visibleTextHeight, contentTop, baseline);
        }
    }
}
