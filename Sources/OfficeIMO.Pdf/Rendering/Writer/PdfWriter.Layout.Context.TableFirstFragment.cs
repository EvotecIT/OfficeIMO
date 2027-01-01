namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Previews only references in the first legal visual fragment used by a preceding keep chain.</summary>
        private IEnumerable<RichSeg> GetFirstTableFootnoteSegments(TableBlock table) {
            PdfTableStyle style = table.GetLayoutStyle(currentOpts);
            int columns = GetTableColumnCount(table);
            if (columns == 0 || table.Rows.Count == 0 || !TableHasFootnotes(table, columns))
                return Enumerable.Empty<RichSeg>();
            style = PreparePairedTableBorders(table, style);
            double gap = GetTableCellSpacing(style);
            int footerStart = table.Rows.Count - style.FooterRowCount;
            double fontSize = GetTableBodyFontSize(style, currentOpts.DefaultFontSize.ToPoints());
            TableColumnLayout columnLayout = ResolveTableColumnLayout(table, currentOpts, style, columns,
                currentOpts.PageWidth.ToPoints() - currentOpts.MarginLeft.ToPoints() - currentOpts.MarginRight.ToPoints(),
                fontSize, style.HeaderRowCount, footerStart);
            PreparedFlowTableRows rows = PrepareFlowTableRows(table, style, columns, columnLayout.Widths,
                gap, gap, style.HeaderRowCount, footerStart);
            var spans = new TableSpanFlow(table, style, columns, style.HeaderRowCount, footerStart);
            double firstHeight = MeasureTableFirstFragmentHeight(table, style, rows, columns, columnLayout.Widths, gap, out bool completes, out int startingRows);
            // The rows above the last one of the group are whole.
            int last = completes ? startingRows : startingRows - 1;
            double left = currentOpts.MarginLeft.ToPoints(), closing = GetClosingTextPadding(style.SpacingAfter.ToPoints());
            IEnumerable<RichSeg> whole = last == 0 ? Enumerable.Empty<RichSeg>() : GetTableGroupFootnoteSegments(table, style, rows, columns,
                columnLayout.Widths, gap, gap, spans, 0, last, y, left, GetMeasuredContinuationFrameHeight(), closing);
            if (completes) return whole;
            double wholeHeight = GetTableRowsHeight(rows.Heights, 0, last, gap);
            int count = rows.LineCounts[last];
            if (!style.KeepTogether && GetTableRowAllowBreakAcrossPages(style, last) && !TableRowHasViewport(table, last, columns)) {
                IReadOnlyList<TableCellLayout> cells = GetTableCellLayouts(table, last, columns);
                if (spans.CoversRow(last)) cells = cells.Where(cell => !spans.Contains(last, cell.Column)).ToArray();
                for (int candidate = 1; candidate <= rows.LineCounts[last]; candidate++) {
                    if (!IsTableRowFragmentBoundaryAllowed(rows.Lines[last], cells, 0, candidate,
                        GetMeasuredContinuationFrameHeight(), requireDefaultFirstFragment: true)) continue;
                    count = candidate;
                    break;
                }
            }
            return whole.Concat(GetTableRowFootnoteSegments(table, style, rows, columns, columnLayout.Widths, gap, gap,
                spans, last, 0, count, y - wholeHeight, firstHeight - wholeHeight, left, GetMeasuredContinuationFrameHeight(), closing));
        }

        /// <summary>Preflights a breakable first row at its first legal cell boundary instead of requiring the entire row.</summary>
        private double MeasureTableFirstFragmentHeight(TableBlock table, PdfTableStyle style, PreparedFlowTableRows rows,
            int columns, double[] widths, double gap, out bool completesFirstRow) =>
            MeasureTableFirstFragmentHeight(table, style, rows, columns, widths, gap, out completesFirstRow, out _);

        /// <summary>
        /// Measures the table's starting group and reports how many leading rows it starts and whether
        /// the last of them is placed whole.
        /// </summary>
        private double MeasureTableFirstFragmentHeight(TableBlock table, PdfTableStyle style, PreparedFlowTableRows rows,
            int columns, double[] widths, double gap, out bool completesMeasuredRows, out int measuredRows) {
            double fullHeight = GetMeasuredContinuationFrameHeight();
            if (MeasureTableHeaderStartingGroup(table, style, rows, columns, widths, gap, fullHeight,
                out completesMeasuredRows, out measuredRows) is double headerGroup) return headerGroup;
            measuredRows = 1;
            return MeasureTableFirstLegalRowFragmentHeight(table, style, rows, columns, widths, gap, 0, fullHeight, out completesMeasuredRows);
        }

        /// <summary>
        /// Measures the group a table with repeated headers starts with, as placement reserves it: the preferred
        /// whole body rows when they fit one frame, otherwise the header and the first body row's first fragment.
        /// Returns null when the table does not keep its header with the first body fragment.
        /// </summary>
        private static double? MeasureTableHeaderStartingGroup(TableBlock table, PdfTableStyle style, PreparedFlowTableRows rows,
            int columns, double[] widths, double gap, double fullHeight, out bool completesMeasuredRows, out int measuredRows) {
            completesMeasuredRows = true;
            measuredRows = 0;
            int rowCount = rows.Heights.Length;
            if (!KeepsRepeatedHeaderWithFirstBodyFragment(style, rowCount)) return null;
            int header = style.HeaderRowCount;
            int preferred = Math.Min(style.MinimumBodyRowsOnFirstPage, rowCount - style.FooterRowCount - header);
            // A row that starts a new page ends the first fragment, so the preferred rows stop before it.
            preferred = Math.Max(0, GetTableRowsBeforePageBreak(style, 0, header + preferred) - header);
            double fragmentGroup = GetTableRowsHeight(rows.Heights, 0, header, gap) + MeasureTableFirstBodyPlacementHeight(table, style,
                rows, columns, widths, gap, header, fullHeight, out bool bodyCompletes, out int bodyRows);
            double preferredGroup = GetTableRowsHeight(rows.Heights, 0, header + preferred, gap);
            if (preferred > 0 && preferredGroup <= fullHeight + 0.001D && preferredGroup > fragmentGroup) {
                measuredRows = header + preferred;
                return preferredGroup;
            }
            completesMeasuredRows = bodyCompletes;
            measuredRows = header + bodyRows;
            return fragmentGroup;
        }

        /// <summary>
        /// Measures what the first body row places beside the header: its first legal fragment, or the
        /// complete visible span when it starts a viewport row group, which must stay on one page.
        /// </summary>
        private static double MeasureTableFirstBodyPlacementHeight(TableBlock table, PdfTableStyle style, PreparedFlowTableRows rows,
            int columns, double[] widths, double gap, int row, double fullHeight) =>
            MeasureTableFirstBodyPlacementHeight(table, style, rows, columns, widths, gap, row, fullHeight, out _, out _);

        private static double MeasureTableFirstBodyPlacementHeight(TableBlock table, PdfTableStyle style, PreparedFlowTableRows rows,
            int columns, double[] widths, double gap, int row, double fullHeight, out bool completesRow, out int rowsCovered) {
            int[] viewportGroups = GetTableViewportRowGroups(table, columns);
            if (StartsTableViewportRowGroup(viewportGroups, row)) {
                completesRow = true;
                rowsCovered = viewportGroups[row] - row + 1;
                return GetTableViewportPlacementHeight(viewportGroups, rows.Heights, row, gap);
            }
            rowsCovered = 1;
            return MeasureTableFirstLegalRowFragmentHeight(table, style, rows, columns, widths, gap, row, fullHeight, out completesRow);
        }

        /// <summary>Measures a row's first legal fragment with the same boundary rules row placement uses.</summary>
        private static double MeasureTableFirstLegalRowFragmentHeight(TableBlock table, PdfTableStyle style, PreparedFlowTableRows rows,
            int columns, double[] widths, double gap, int row, double fullHeight, out bool completesRow) {
            completesRow = true;
            if (style.KeepTogether || !GetTableRowAllowBreakAcrossPages(style, row) || TableRowHasViewport(table, row, columns))
                return rows.Heights[row];
            IReadOnlyList<TableCellLayout> cells = GetTableCellLayouts(table, row, columns);
            var spanFlow = new TableSpanFlow(table, style, columns, style.HeaderRowCount,
                table.Rows.Count - style.FooterRowCount);
            bool hasIndependentSpan = spanFlow.CoversRow(row);
            if (hasIndependentSpan)
                cells = cells.Where(cell => !spanFlow.Contains(row, cell.Column)).ToArray();
            for (int count = 1; count <= rows.LineCounts[row]; count++) {
                if (IsTableRowFragmentBoundaryAllowed(rows.Lines[row], cells, 0, count, fullHeight, requireDefaultFirstFragment: true)) {
                    double height = MeasurePreparedTableRowSegmentHeight(table, style, rows, columns, widths, gap,
                        row, 0, count, suppressCellObjects: false);
                    completesRow = !hasIndependentSpan && count == rows.LineCounts[row];
                    // No line before the last suits all cells, but each cell can still have a break of its own.
                    if (!rows.KeepsSharedBoundary && count > 1 && count == rows.LineCounts[row] &&
                        MeasureOwnCellFirstFragments(table, style, rows, cells, spanFlow, columns, widths, gap, row, fullHeight) is double own &&
                        own < height - 0.001D) {
                        completesRow = false;
                        return own;
                    }
                    return hasIndependentSpan ? Math.Min(height, rows.IntrinsicHeights[row]) : height;
                }
            }
            completesRow = !hasIndependentSpan;
            return rows.Heights[row];
        }

        /// <summary>
        /// Measures the least a row places when every cell breaks on its own: the tallest of the cells' first legal
        /// fragments. Returns null for a row that keeps one boundary for all its cells.
        /// </summary>
        private static double? MeasureOwnCellFirstFragments(TableBlock table, PdfTableStyle style, PreparedFlowTableRows rows,
            IReadOnlyList<TableCellLayout> cells, TableSpanFlow spanFlow, int columns, double[] widths, double gap, int row, double fullHeight) {
            if (cells.Count < 2 || cells.Any(cell => cell.TextRotation != 0) || IsTableRowCoveredByMergedCell(table, spanFlow, row, columns)) return null;
            double tallest = Math.Max(GetTableRowFixedHeight(style, row) ?? GetTableRowMinHeight(style, row),
                GetTableRowInitialTextHeight(table, row, columns, rows.Leadings[row]) +
                GetTableRowMaxPaddingTop(table, style, row, columns) + GetTableRowMaxPaddingBottom(table, style, row, columns));
            foreach (TableCellLayout cell in cells) {
                TableCellTextLayout layout = rows.Lines[row][cell.Column];
                var single = new[] { cell };
                int count = 1;
                while (count < layout.Lines.Count &&
                    !IsTableRowFragmentBoundaryAllowed(rows.Lines[row], single, 0, count, fullHeight, requireDefaultFirstFragment: true)) count++;
                double left = GetTableCellPaddingLeft(style, row, cell.Column), right = GetTableCellPaddingRight(style, row, cell.Column);
                tallest = Math.Max(tallest, MeasureTableCellContentHeight(cell, layout, 0, count, rows.Leadings[row],
                    GetTableCellWidth(widths, cell.Column, cell.ColumnSpan, gap) - left - right, includeObjects: true) +
                    GetTableCellPaddingTop(style, row, cell.Column) + GetTableCellPaddingBottom(style, row, cell.Column));
            }
            return tallest;
        }

        /// <summary>Measures a row-column table row's first legal fragment, including the cell spacing a whole row reserves.</summary>
        private static double MeasureColTableFirstLegalRowFragmentHeight(ColTable table, int row, double fullHeight) {
            double gap = GetTableCellSpacing(table.Style);
            int[] viewportGroups = GetTableViewportRowGroups(table.Block, table.Columns);
            if (StartsTableViewportRowGroup(viewportGroups, row))
                return GetTableViewportPlacementHeight(viewportGroups, table.RowHeights, row, gap);
            int count = table.RowLineCounts[row];
            if (!table.Style.KeepTogether && GetTableRowAllowBreakAcrossPages(table.Style, row) &&
                !TableRowHasViewport(table.Block, row, table.Columns)) {
                IReadOnlyList<TableCellLayout> cells = GetTableCellLayouts(table.Block, row, table.Columns);
                for (int candidate = 1; candidate <= table.RowLineCounts[row]; candidate++) {
                    if (!IsTableRowFragmentBoundaryAllowed(table.RowLines[row], cells, 0, candidate, fullHeight,
                        requireDefaultFirstFragment: true)) continue;
                    count = candidate;
                    break;
                }
            }
            double height = MeasureColTableRowSegmentHeight(table, row, 0, count, suppressCellObjects: false);
            // A whole row reserves its trailing cell spacing when placed; a partial fragment does not.
            return height + (count == table.RowLineCounts[row] ? GetTableRowGapAfter(row, table.RowHeights.Length, gap) : 0D);
        }

        private static double MeasureColTableRowSegmentHeight(ColTable table, int rowIndex, int startLine, int lineCount,
            bool suppressCellObjects) {
            if (startLine == 0 && lineCount == table.RowLineCounts[rowIndex]) return table.RowHeights[rowIndex];
            TableBlock block = table.Block;
            PdfTableStyle style = table.Style;
            double columnGap = GetTableCellSpacing(style);
            double rowLeading = table.RowLeadings[rowIndex];
            double segmentHeight = GetTableRowInitialTextHeight(block, rowIndex, table.Columns, rowLeading) +
                GetTableRowMaxPaddingTop(block, style, rowIndex, table.Columns) +
                GetTableRowMaxPaddingBottom(block, style, rowIndex, table.Columns);
            foreach (TableCellLayout cell in GetTableCellLayouts(block, rowIndex, table.Columns)) {
                double cellWidth = GetTableCellWidth(table.ColumnWidths, cell.Column, cell.ColumnSpan, columnGap);
                double innerWidth = cellWidth - GetTableCellPaddingLeft(style, rowIndex, cell.Column) -
                    GetTableCellPaddingRight(style, rowIndex, cell.Column);
                TableCellTextLayout lines = table.RowLines[rowIndex][cell.Column];
                int visibleLineCount = Math.Max(0, Math.Min(lineCount, lines.LineCount - startLine));
                double cellContentHeight = MeasureTableCellContentHeight(cell, lines, startLine, visibleLineCount, rowLeading, innerWidth,
                    !suppressCellObjects && startLine == 0) +
                    GetTableCellPaddingTop(style, rowIndex, cell.Column) + GetTableCellPaddingBottom(style, rowIndex, cell.Column);
                segmentHeight = Math.Max(segmentHeight, cellContentHeight);
            }

            // Keep first-fragment fitting consistent with the configured row height and drawing.
            return startLine == 0 ? Math.Max(segmentHeight, GetTableRowFixedHeight(style, rowIndex) ?? GetTableRowMinHeight(style, rowIndex)) : segmentHeight;
        }

        /// <summary>
        /// Measures the leading header rows together with the first legal fragment of the first body row.
        /// Returns zero when the style does not keep the header with that fragment or the table has no body row.
        /// </summary>
        private static double MeasureTableHeaderFirstBodyHeight(PdfTableStyle style, double[] heights, double gap,
            Func<int, double> measureFirstBodyFragment) {
            if (!KeepsRepeatedHeaderWithFirstBodyFragment(style, heights.Length)) return 0D;
            return GetTableRowsHeight(heights, 0, style.HeaderRowCount, gap) + measureFirstBodyFragment(style.HeaderRowCount);
        }

        /// <summary>
        /// Whole body rows that planners working in whole rows keep with the leading header rows.
        /// Repeated headers keep at least one, so a block-content table never starts with the header alone.
        /// </summary>
        private static int GetTableFirstPageBodyRowPreference(PdfTableStyle style, int rowCount) =>
            KeepsRepeatedHeaderWithFirstBodyFragment(style, rowCount)
                ? Math.Max(1, style.MinimumBodyRowsOnFirstPage) : style.MinimumBodyRowsOnFirstPage;

        /// <summary>
        /// Repeated header rows start with at least the first legal fragment of the following body row, unless that row
        /// starts a new page.
        /// </summary>
        private static bool KeepsRepeatedHeaderWithFirstBodyFragment(PdfTableStyle style, int rowCount) =>
            !style.KeepsRepeatedHeaderWithWholeRowsOnly && style.HeaderRowCount > 0 &&
            GetTableRepeatHeaderRowCount(style) > 0 && rowCount - style.FooterRowCount > style.HeaderRowCount &&
            !GetTableRowPageBreakBefore(style, style.HeaderRowCount);
    }
}
