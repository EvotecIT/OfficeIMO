namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Paints merged-cell fragments only after their physical rows have been admitted to this frame.</summary>
        private void FlushTableSpanFragments(TableBlock table, PdfTableStyle style, TableSpanFlow flow,
            PreparedFlowTableRows rows, double[] columnWidths, double columnGap, double rowGap,
            double tableX, int? tableStructureElementIndex, ref StringBuilder? pairedBorders,
            int completedRow = -1, double cornerRadius = 0D, double fullFrameHeight = double.PositiveInfinity,
            bool logicalTopBoundary = true, bool logicalBottomBoundary = true, double closingPadding = 0D,
            Dictionary<(int Row, int Column), int>? acceptedLineCounts = null, CollapsedTableBorders? collapsedBorders = null) {
            // Alignment belongs to the complete logical cell, not each page fragment. Word tables align the text in its first fragment.
            foreach (TableSpanCellFlow span in flow.ActiveCells) {
                if (span.Height <= .001D || span.AlignmentLeadingHeight.HasValue) continue;
                if (style.GrowLastSpannedRow && completedRow >= 0 && span.EndRow != completedRow + 1) continue;
                span.AlignmentLeadingHeight = ResolveTableSpanAlignmentLeadingHeight(span, style, rows, columnWidths, columnGap, rowGap, span.Height);
            }
            // Paint every deferred fill before any adjacent span's content or borders.
            foreach (TableSpanCellFlow span in flow.ActiveCells) {
                if (span.Height <= .001D || completedRow >= 0 && span.EndRow != completedRow + 1 ||
                    style.CellFills?.TryGetValue((span.Row, span.Cell.Column), out global::OfficeIMO.OfficeColor fill) != true) continue;
                cancellationToken.ThrowIfCancellationRequested();
                TableCellLayout cell = span.Cell;
                double x = tableX;
                for (int column = 0; column < cell.Column; column++) x += columnWidths[column] + columnGap;
                double width = GetTableCellWidth(columnWidths, cell.Column, cell.ColumnSpan, columnGap);
                int admitted = acceptedLineCounts != null ? acceptedLineCounts[(span.Row, span.Cell.Column)]
                    : GetTableSpanAdmittedLineCount(span, style, rows, fullFrameHeight,
                        span.EndRow == table.Rows.Count ? closingPadding : 0D, completesRows: completedRow >= 0);
                bool continues = completedRow < 0 || span.ConsumedLines + admitted < GetTableSpanLineCount(span, rows);
                var corners = GetTableSpanFragmentCorners(table, span, columnWidths.Length, cornerRadius,
                    logicalTopBoundary, logicalBottomBoundary, continues);
                bool rounded = corners.TopLeft || corners.TopRight || corners.BottomRight || corners.BottomLeft;
                if (rounded) BeginRoundedClip(sb, x, span.Top - span.Height, width, span.Height, cornerRadius,
                    corners.TopLeft, corners.TopRight, corners.BottomRight, corners.BottomLeft);
                DrawRowFill(sb, fill, x, span.Top - span.Height, width, span.Height, emitGeneratedStructure);
                if (rounded) EndRoundedClip(sb);
            }
            foreach (TableSpanCellFlow span in flow.ActiveCells) {
                if (span.Height <= .001D || completedRow >= 0 && span.EndRow != completedRow + 1) continue;
                cancellationToken.ThrowIfCancellationRequested();
                int row = span.Row;
                TableCellLayout cell = span.Cell;
                bool continuation = span.DestinationEmitted;
                double x = tableX;
                for (int column = 0; column < cell.Column; column++) x += columnWidths[column] + columnGap;
                double width = GetTableCellWidth(columnWidths, cell.Column, cell.ColumnSpan, columnGap);
                double bottom = span.Top - span.Height;
                int? rowStructure = span.RowStructure == null ? RegisterStructureContainer("TR", tableStructureElementIndex) : null;
                TableCellTextLayout lines = rows.Lines[row][cell.Column];
                int admittedLines = acceptedLineCounts != null ? acceptedLineCounts[(span.Row, span.Cell.Column)]
                    : GetTableSpanAdmittedLineCount(span, style, rows, fullFrameHeight,
                        span.EndRow == table.Rows.Count ? closingPadding : 0D, completesRows: completedRow >= 0);
                bool continues = completedRow < 0 || span.ConsumedLines + admittedLines < GetTableSpanLineCount(span, rows);
                var corners = GetTableSpanFragmentCorners(table, span, columnWidths.Length, cornerRadius,
                    logicalTopBoundary, logicalBottomBoundary, continues);
                bool topLeft = corners.TopLeft, topRight = corners.TopRight;
                bool bottomLeft = corners.BottomLeft, bottomRight = corners.BottomRight;
                bool rounded = topLeft || topRight || bottomLeft || bottomRight;
                if (style.CellFills?.ContainsKey((row, cell.Column)) == true) {
                    // The opaque fill covered the earlier row grid. Restore its perimeter
                    // after all fills, before text and any explicit cell-border overrides.
                    if (style.BorderColor.HasValue && style.BorderWidth.ToPoints() > 0D) {
                        var grid = new PdfCellBorder { Color = style.BorderColor, Width = style.BorderWidth };
                        if (rounded) DrawRoundedCellBorder(sb, grid, x, bottom, width, span.Height, cornerRadius,
                            style.BorderWidth.ToPoints(), topLeft, topRight, bottomRight, bottomLeft, emitGeneratedStructure);
                        else DrawCellBorder(sb, grid, x, bottom, width, span.Height, emitGeneratedStructure);
                    }
                    if (span.FirstFragmentRow == row && row > 0) {
                        bool headerBefore = row - 1 < style.HeaderRowCount;
                        global::OfficeIMO.OfficeColor? separator = headerBefore ? style.HeaderSeparatorColor ?? style.RowSeparatorColor : style.RowSeparatorColor;
                        double separatorWidth = headerBefore && style.HeaderSeparatorWidth.ToPoints() > 0D ? style.HeaderSeparatorWidth.ToPoints() : style.RowSeparatorWidth.ToPoints();
                        if (separator.HasValue && separatorWidth > 0D) DrawHLine(sb, separator.Value, separatorWidth, x, x + width, span.Top, emitGeneratedStructure);
                    }
                    if (!continues && style.RowSeparatorColor.HasValue && style.RowSeparatorWidth.ToPoints() > 0D)
                        DrawHLine(sb, style.RowSeparatorColor.Value, style.RowSeparatorWidth.ToPoints(), x, x + width, bottom, emitGeneratedStructure);
                }
                int take = span.Content != null ? PaintTableSpanContent(style, span, x, width, fullFrameHeight, completedRow, rowStructure)
                    : RenderFlowTableCellContent(table, style, cell, lines, row, span.ConsumedLines,
                    admittedLines, x, span.Top, width, span.Height,
                    rows.Sizes[row], rows.Leadings[row], rows.RunFontSizeScales[row], rows.Bold[row],
                    renderAsHeader: false, wholeRowSegment: span.ConsumedLines == 0 && completedRow >= 0,
                    suppressCellObjects: true, style.TextColor, rowStructure, span.RowStructure,
                    fragmentRowSpan: span.LastFragmentRow - span.FirstFragmentRow + 1,
                    includeNamedDestination: !span.DestinationEmitted,
                    verticalOffsetOverride: Math.Max(0D, (span.AlignmentLeadingHeight ?? 0D) - span.ProcessedHeight));
                span.ConsumedLines += take;
                span.DestinationEmitted = true;
                PdfCellBorder? border = null;
                bool hasBorderOverride = style.CellBorders?.TryGetValue((row, cell.Column), out border) == true;
                if (hasBorderOverride && (HasRenderableCellBorder(border) || collapsedBorders?.Breaks != null)) {
                    border = PrepareTableSpanFragmentBorder(border!, span, continuation, continues);
                    if (style.BreakRow is { } opening && (continuation || row == opening)) border = style.BreakBorders!.Open(border, opening);
                    StringBuilder output = HasPairedCellBorder(border) || flow.HasDeferredFills
                        ? pairedBorders ??= new StringBuilder() : sb;
                    if (rounded && !border.HasHiddenSegments)
                        DrawRoundedCellBorder(output, border, x, bottom, width, span.Height, cornerRadius,
                            style.BorderColor.HasValue ? style.BorderWidth.ToPoints() : 0D, topLeft, topRight, bottomRight, bottomLeft,
                            emitGeneratedStructure, GetTableCellDiagonalFrame(cell, x, bottom, width, span.Height), collapsedBorders: collapsedBorders);
                    else
                        DrawCellBorder(output, border, x, bottom, width, span.Height, emitGeneratedStructure,
                            span.FragmentRowHeights.ToArray(),
                            GetCellBorderSegmentLengths(columnWidths, cell.Column, cell.ColumnSpan, columnGap),
                            GetTableCellDiagonalFrame(cell, x, bottom, width, span.Height), collapsedBorders: collapsedBorders);
                } else if (!hasBorderOverride && style.BorderColor.HasValue && style.BorderWidth.ToPoints() > 0D && (continuation || continues)) {
                    // The ordinary row grid omits horizontal edges inside a span.
                    // Close that grid only where this span crosses a physical frame.
                    DrawCellBorder(sb, new PdfCellBorder {
                        Color = style.BorderColor, Width = style.BorderWidth,
                        Top = continuation, Bottom = continues, Left = false, Right = false
                    }, x, bottom, width, span.Height, emitGeneratedStructure);
                }
                span.ProcessedHeight += span.Height;
                span.Height = 0D;
            }
        }

        private static double ResolveTableSpanAlignmentLeadingHeight(TableSpanCellFlow span, PdfTableStyle style,
            PreparedFlowTableRows rows, double[] widths, double columnGap, double rowGap, double? firstFragmentHeight = null) {
            if (span.AlignmentLeadingHeight.HasValue) return span.AlignmentLeadingHeight.Value;
            if (span.Content != null) return 0D;
            OfficeTextVerticalAlignment alignment = GetTableCellVerticalAlignment(style, span.Row, span.Cell.Column, span.Cell.ColumnSpan);
            if (alignment == OfficeTextVerticalAlignment.Top) return 0D;
            TableCellTextLayout text = rows.Lines[span.Row][span.Cell.Column];
            double innerWidth = GetTableCellWidth(widths, span.Cell.Column, span.Cell.ColumnSpan, columnGap) -
                GetTableCellPaddingLeft(style, span.Row, span.Cell.Column) - GetTableCellPaddingRight(style, span.Row, span.Cell.Column);
            double cellHeight = GetTableCellHeight(rows.Heights, span.Row, span.Cell.RowSpan, rowGap);
            // Word places the text in the part of the cell on its first page, where text that is longer starts at the top.
            if (style.GrowLastSpannedRow && firstFragmentHeight is { } fragment && span.ProcessedHeight <= 0D) cellHeight = Math.Min(cellHeight, fragment);
            double logicalHeight = cellHeight -
                GetTableCellPaddingTop(style, span.Row, span.Cell.Column) - GetTableCellPaddingBottom(style, span.Row, span.Cell.Column);
            double textHeight = MeasureTableCellContentHeight(span.Cell, text, 0, text.LineCount,
                rows.Leadings[span.Row], innerWidth, includeObjects: false);
            double unusedHeight = Math.Max(0D, logicalHeight - textHeight);
            if (alignment != OfficeTextVerticalAlignment.Center) return unusedHeight;
            // The offset is taken from the height the lines are admitted into, so it must leave room for complete lines.
            double trailing = GetTrailingLineSpacing(style, span.Cell, text, 0, text.LineCount, rows.Leadings[span.Row]);
            return Math.Min(unusedHeight, GetCenteredTableCellOffset(logicalHeight, textHeight, trailing));
        }

        /// <summary>
        /// Counts the lines of a merged cell that its rows in this frame hold. When the cell goes on after the page, an imported Word table
        /// also needs room for the space after a paragraph to end the paragraph there.
        /// </summary>
        private static int GetTableSpanAdmittedLineCount(TableSpanCellFlow span, PdfTableStyle style,
            PreparedFlowTableRows rows, double fullFrameHeight, double closingPadding,
            double? fragmentHeight = null, double? processedHeight = null, double? alignmentLeadingHeight = null, bool? completesRows = null) {
            int row = span.Row;
            TableCellLayout cell = span.Cell;
            TableCellTextLayout lines = rows.Lines[row][cell.Column];
            // A last row of exact height cuts the text that is left, as it cuts its own.
            if (completesRows == true && EndsInExactHeight(style, span)) return Math.Max(0, lines.LineCount - span.ConsumedLines);
            double padding = GetTableCellPaddingTop(style, row, cell.Column) + GetTableCellPaddingBottom(style, row, cell.Column);
            double leadingHeight = Math.Max(0D, (alignmentLeadingHeight ?? span.AlignmentLeadingHeight ?? 0D) -
                (processedHeight ?? span.ProcessedHeight));
            double available = Math.Max(0D, (fragmentHeight ?? span.Height) - padding - leadingHeight);
            int count = LimitTableCellLineCountToHeight(lines, span.ConsumedLines,
                Math.Max(0, lines.LineCount - span.ConsumedLines), rows.Leadings[row], available);
            double fullTextHeight = Math.Max(0D, fullFrameHeight - closingPadding - padding);
            if (completesRows == false && style.GrowLastSpannedRow)
                count = LimitLinesToParagraphSpacing(lines, span.ConsumedLines, count, rows.Leadings[row], available, fullTextHeight,
                    keepsFirstLine: !style.UsesWord2013TableLayout);
            return LimitTableRowFragmentToParagraphBoundaries(rows.Lines[row], new[] { cell },
                span.ConsumedLines, count, fullTextHeight, available + .001D < fullTextHeight);
        }

        /// <summary>Takes back the last line of a paragraph whose following space is cut off here but not by a whole frame.</summary>
        private static int LimitLinesToParagraphSpacing(TableCellTextLayout lines, int startLine, int count, double fallbackLeading,
            double available, double fullTextHeight, bool keepsFirstLine) {
            if (lines.ParagraphRanges == null) return count;
            foreach (TableCellParagraphRange range in lines.ParagraphRanges) {
                int last = range.StartLine + range.LineCount - 1;
                if (last < startLine) continue;
                if (last >= startLine + count) break;
                double own = range.Paragraph.SpacingAfter.ToPoints() + GetRichLineHeight(lines.LineBoxHeights, last, fallbackLeading);
                double before = startLine == 0 ? lines.TopSpacing : 0D;
                for (int line = startLine; line < last; line++) {
                    double height = GetRichLineHeight(lines.LineHeights, line, fallbackLeading);
                    if (line < range.StartLine) before += height;
                    else own += height;
                }
                if (before + own <= available + .001D || own > fullTextHeight + .001D) continue;
                return keepsFirstLine ? Math.Max(1, last - startLine) : last - startLine;
            }
            return count;
        }

        private static (bool TopLeft, bool TopRight, bool BottomRight, bool BottomLeft) GetTableSpanFragmentCorners(
            TableBlock table, TableSpanCellFlow span, int columns, double radius,
            bool logicalTop, bool logicalBottom, bool continues) {
            bool top = radius > 0D && logicalTop && span.Row == 0 && !span.DestinationEmitted;
            bool bottom = radius > 0D && logicalBottom && span.EndRow == table.Rows.Count && !continues;
            bool left = span.Cell.Column == 0, right = span.Cell.Column + span.Cell.ColumnSpan == columns;
            return (top && left, top && right, bottom && right, bottom && left);
        }

        /// <summary>Reserves any text carried from earlier frames in a flexible span's final physical row.</summary>
        private static void ReserveTableSpanRemainder(TableSpanFlow flow, PdfTableStyle style,
            PreparedFlowTableRows rows, double[] columnWidths, double columnGap, int rowIndex, double maximumHeight) {
            if (GetTableRowFixedHeight(style, rowIndex).HasValue) return;
            if (flow.CoversRow(rowIndex))
                rows.Heights[rowIndex] = Math.Max(rows.IntrinsicHeights[rowIndex], Math.Min(rows.Heights[rowIndex], maximumHeight));
            foreach (TableSpanCellFlow span in flow.ActiveCells) {
                if (span.EndRow != rowIndex + 1) continue;
                TableCellLayout cell = span.Cell;
                if (span.Content != null) {
                    if (span.Content.HasRemaining)
                        rows.Heights[rowIndex] = Math.Max(rows.Heights[rowIndex], Math.Min(span.Content.RemainingHeight +
                            GetTableCellPaddingTop(style, span.Row, cell.Column) + GetTableCellPaddingBottom(style, span.Row, cell.Column) - span.Height, maximumHeight));
                    continue;
                }
                TableCellTextLayout lines = rows.Lines[span.Row][cell.Column];
                int remaining = Math.Max(0, lines.LineCount - span.ConsumedLines);
                if (remaining == 0) continue;
                double innerWidth = GetTableCellWidth(columnWidths, cell.Column, cell.ColumnSpan, columnGap) -
                    GetTableCellPaddingLeft(style, span.Row, cell.Column) - GetTableCellPaddingRight(style, span.Row, cell.Column);
                double required = MeasureTableCellContentHeight(cell, lines, span.ConsumedLines, remaining,
                    rows.Leadings[span.Row], innerWidth, includeObjects: false) +
                    GetTableCellPaddingTop(style, span.Row, cell.Column) + GetTableCellPaddingBottom(style, span.Row, cell.Column);
                rows.Heights[rowIndex] = Math.Max(rows.Heights[rowIndex], Math.Min(required - span.Height, maximumHeight));
            }
        }

        private static int GetTableSpanRemainingLineCount(TableSpanFlow flow, PreparedFlowTableRows rows, int rowIndex) {
            int remaining = 0;
            List<TableSpanCellFlow> active = flow.ActiveCells;
            for (int index = 0; index < active.Count; index++) {
                TableSpanCellFlow span = active[index];
                if (span.EndRow == rowIndex + 1)
                    remaining = Math.Max(remaining, GetTableSpanLineCount(span, rows) - span.ConsumedLines);
            }
            return remaining;
        }

        /// <summary>The lines of a merged cell. Ordered blocks have none; they count as one more while some are left.</summary>
        private static int GetTableSpanLineCount(TableSpanCellFlow span, PreparedFlowTableRows rows) => span.Content != null
            ? span.ConsumedLines + (span.Content.HasRemaining ? 1 : 0) : rows.Lines[span.Row][span.Cell.Column].LineCount;

        private static double MeasureTableSpanRemainderHeight(TableSpanFlow flow, PdfTableStyle style,
            PreparedFlowTableRows rows, double[] widths, double columnGap, int rowIndex,
            double? minimumFragmentFrameHeight = null, bool subtractAdmittedHeight = false) {
            double height = 0D;
            foreach (TableSpanCellFlow span in flow.ActiveCells) {
                if (span.EndRow != rowIndex + 1) continue;
                if (span.Content != null) {
                    if (!span.Content.HasRemaining) continue;
                    double orderedHeight = span.Content.RemainingHeight + GetTableCellPaddingTop(style, span.Row, span.Cell.Column) +
                        GetTableCellPaddingBottom(style, span.Row, span.Cell.Column);
                    height = Math.Max(height, Math.Min(orderedHeight, minimumFragmentFrameHeight ?? double.PositiveInfinity) -
                        (subtractAdmittedHeight ? span.Height : 0D));
                    continue;
                }
                TableCellTextLayout lines = rows.Lines[span.Row][span.Cell.Column];
                int count = Math.Max(0, lines.LineCount - span.ConsumedLines);
                if (count == 0) continue;
                double innerWidth = GetTableCellWidth(widths, span.Cell.Column, span.Cell.ColumnSpan, columnGap) -
                    GetTableCellPaddingLeft(style, span.Row, span.Cell.Column) - GetTableCellPaddingRight(style, span.Row, span.Cell.Column);
                double minimumRelaxationHeight = 0D;
                if (minimumFragmentFrameHeight.HasValue) {
                    double textHeight = Math.Max(0D, minimumFragmentFrameHeight.Value -
                        GetTableCellPaddingTop(style, span.Row, span.Cell.Column) - GetTableCellPaddingBottom(style, span.Row, span.Cell.Column));
                    int maximum = LimitTableCellLineCountToHeight(lines, span.ConsumedLines, count, rows.Leadings[span.Row], textHeight);
                    // Admission relaxes an impossible paragraph boundary only in a full
                    // fresh frame. Optional spacing must leave that entire frame available.
                    count = 1;
                    bool boundaryFound = false;
                    for (int candidate = 1; candidate <= maximum; candidate++) {
                        if (!IsTableRowFragmentBoundaryAllowed(rows.Lines[span.Row], new[] { span.Cell },
                            span.ConsumedLines, candidate, textHeight)) continue;
                        count = candidate;
                        boundaryFound = true;
                        break;
                    }
                    if (!boundaryFound && maximum > 0) minimumRelaxationHeight = minimumFragmentFrameHeight.Value;
                }
                double required = MeasureTableCellContentHeight(span.Cell, lines, span.ConsumedLines,
                    count, rows.Leadings[span.Row], innerWidth, includeObjects: false) +
                    GetTableCellPaddingTop(style, span.Row, span.Cell.Column) + GetTableCellPaddingBottom(style, span.Row, span.Cell.Column);
                height = Math.Max(height, Math.Max(required, minimumRelaxationHeight) -
                    (subtractAdmittedHeight ? span.Height : 0D));
            }
            return height;
        }
    }
}
