using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private void RenderDeferredTableFlowBlock(DeferredTableBlock deferredTable, IPdfBlock? nextBlock, System.Collections.Generic.IList<IPdfBlock> blockList, int blockIndex) {
            PdfTableStyle style = deferredTable.Style ?? currentOpts.DefaultDeferredTableStyleSnapshot ?? PdfTableStyles.Light();
            ThrowIfTablePageSummaryUnsupported(style, "deferred tables");
            if (style.Position is { VerticalAlignment: not PdfTableVerticalAlignment.Top })
                throw new ArgumentException("Deferred floating tables support top alignment; use an eager table for center or bottom alignment.", nameof(deferredTable));
            double flowYBeforeTable = y;
            LayoutResult.Page? pageBeforeTable = currentPage;
            StringBuilder? pairedBorders = style.CellBorders?.Values.Any(HasPairedCellBorder) == true ? new StringBuilder() : null;
            foreach (DeferredTableBatch batch in deferredTable.CreateBatches(style)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (PdfFootnoteTraversal.References(batch.Table).Any())
                    throw new NotSupportedException("Page-associated footnote references are not supported in deferred tables. Use an eager table.");
                RenderTableFlowBlock(
                    batch.Table,
                    batch.IsLast ? nextBlock : null,
                    blockList,
                    blockIndex,
                    skipInitialHeaderRows: !batch.IsFirst,
                    bodyRowOffset: batch.BodyRowOffset,
                    logicalTopBoundary: batch.IsFirst,
                    logicalBottomBoundary: batch.IsLast,
                    restoreVerticalFlow: false,
                    preparedPairedStyle: pairedBorders == null ? null : PrepareDeferredPairedTableBorders(batch, style),
                    deferredPairedBorders: pairedBorders);
                if (!batch.IsLast) y -= GetTableCellSpacing(style);
            }
            if (pairedBorders != null) sb.Append(pairedBorders);
            if (style.Position != null || !style.ConsumesVerticalFlow && ReferenceEquals(currentPage, pageBeforeTable)) {
                y = ReferenceEquals(currentPage, pageBeforeTable) ? flowYBeforeTable : GetCurrentFramePageStartY();
            }
        }

        private void RenderTableFlowBlock(TableBlock tb, IPdfBlock? nextBlock, System.Collections.Generic.IList<IPdfBlock> blockList, int blockIndex, bool skipInitialHeaderRows = false, int bodyRowOffset = 0, bool logicalTopBoundary = true, bool logicalBottomBoundary = true, bool restoreVerticalFlow = true, PdfTableStyle? preparedPairedStyle = null, StringBuilder? deferredPairedBorders = null) {
            PdfTableStyle style = AlignNumericColumnHeaders(tb, tb.GetLayoutStyle(currentOpts));
            if (cutsRunningStory && style.KeepTogether) {
                style = style.Clone();
                style.KeepTogether = false;
            }
            if (HasContainedCellBlocks(tb)) {
                ThrowIfTablePageSummaryUnsupported(style, "tables with block content in cells");
                if (skipInitialHeaderRows || bodyRowOffset != 0 || !logicalTopBoundary || !logicalBottomBoundary || !restoreVerticalFlow)
                    throw new NotSupportedException("Ordered cell content requires an eager inline table.");
                RenderContainedCellTable(tb, style, blockList, blockIndex, nextBlock);
                return;
            }
            double textClipBleed = GetTableCellClipBleed(style, currentOpts);
            double flowYBeforeTable = y;
            LayoutResult.Page? pageBeforeTable = currentPage;
            int cols = GetTableColumnCount(tb);
            if (cols == 0) return;
            double padLeft = GetTableCellPaddingLeft(style);
            double padRight = GetTableCellPaddingRight(style);
            double padTop = GetTableCellPaddingTop(style);
            double padBottom = GetTableCellPaddingBottom(style);
            double cellSpacing = GetTableCellSpacing(style);
            double colGapPx = cellSpacing;
            double rowGapPx = cellSpacing;
            double size = GetTableBodyFontSize(style, currentOpts.DefaultFontSize.ToPoints());
            ValidateFlowTable(tb, style, cols);
            int headerRowCount = style.HeaderRowCount;
            int footerRowCount = style.FooterRowCount;
            int footerStartRowIndex = tb.Rows.Count - footerRowCount;
            if (skipInitialHeaderRows || bodyRowOffset != 0 || !logicalTopBoundary || !logicalBottomBoundary || !restoreVerticalFlow)
                ThrowIfTablePageSummaryUnsupported(style, "deferred tables");
            TablePageSummaryState? pageSummary = CreateTablePageSummaryState(tb, style, cols, headerRowCount, footerStartRowIndex);

            style = preparedPairedStyle ?? PreparePairedTableBorders(tb, style);
            StringBuilder? pairedBorders = deferredPairedBorders;
            var collapsedBorders = style.CollapseHorizontalCellBorders ? new CollapsedTableBorders(style.BreakBorders) : null;
            using TableLineScope lines = CollectTableLines();
            double contentWidth = currentOpts.PageWidth.ToPoints() - currentOpts.MarginLeft.ToPoints() - currentOpts.MarginRight.ToPoints();
            PreparedTableGeometry initialGeometry = PrepareTableGeometry(tb, style, contentWidth, logicalTopBoundary, logicalBottomBoundary);
            style = initialGeometry.Style;
            // Header rows too tall for a page no longer repeat once the rows are fitted to it.
            int repeatHeaderRowCount = GetTableRepeatHeaderRowCount(style);
            double tableWidth = initialGeometry.Width;
            double[] colPixel = initialGeometry.Widths;
            PreparedFlowTableRows preparedRows = initialGeometry.Rows;
            var rowLines = preparedRows.Lines;
            var rowLineCounts = preparedRows.LineCounts;
            var rowHeights = preparedRows.Heights;
            var rowLeadings = preparedRows.Leadings;
            var rowSizes = preparedRows.Sizes;
            var rowBold = preparedRows.Bold;
            var spanFlow = new TableSpanFlow(tb, style, cols, headerRowCount, footerStartRowIndex);
            bool tableHasFootnotes = TableHasFootnotes(tb, cols);
            if (pageSummary != null && tableHasFootnotes)
                throw new NotSupportedException("Table page summaries and repeated footer rows are not supported for tables with footnote references.");
            // Admission rules such as KeepTogether measure the closing footer with the values it shows when the
            // whole table lands on one page, not with its unresolved tokens.
            void ApplyResolvedFooterHeights() {
                if (pageSummary != null && PrepareTableSummaryRows(pageSummary, TableSummaryRowKind.FinalFooter,
                        pageSummary.PageWithRemainder(headerRowCount), style, cols, colPixel, rowGapPx) is { } resolvedFooter) {
                    for (int footer = 0; footer < resolvedFooter.Rows.Heights.Length; footer++)
                        rowHeights[footerStartRowIndex + footer] = resolvedFooter.Rows.Heights[footer];
                }
            }
            ApplyResolvedFooterHeights();
            var remainingRowHeights = new double[rowHeights.Length + 1];
            for (int row = rowHeights.Length - 1; row >= 0; row--)
                remainingRowHeights[row] = rowHeights[row] +
                    GetTableRowGapAfter(row, rowHeights.Length, rowGapPx) + remainingRowHeights[row + 1];
            double tableCornerRadius = initialGeometry.CornerRadius;
            double xOrigin = ResolveTableX(tb.Alignment, style, currentOpts.MarginLeft.ToPoints(), contentWidth, tableWidth);
            if (style.Position is { } horizontalPosition) xOrigin = PositionTableX(horizontalPosition, tableWidth, tb, style) + style.HorizontalOffset.ToPoints();

            // Space kept free under the current body row for the page footer rows of a table with page summaries.
            double summaryReserve = 0D;
            // A positioned table in a header or footer cannot move to another page; like Word,
            // it may run past the page edge, where the page clips it.
            // So does a Word frame placed against the body page.
            bool unboundedFloat = style.Position is { } floatPosition && (isRunningContent || KeepsFloatOnPage(floatPosition));
            // A margin-anchored table of a single row taller than the text area, such as a Word frame, runs past the
            // bottom margin, so the page bounds it instead. Tables with more rows, including one-row batches of a
            // longer deferred table, split at the margin.
            bool pageBounded = style.Position?.VerticalAnchor == PdfTableAnchor.Page ||
                style.Position?.VerticalAnchor == PdfTableAnchor.Margin && rowHeights.Length == 1 &&
                logicalTopBoundary && logicalBottomBoundary &&
                remainingRowHeights[0] > GetFullPageContentHeight() + .001D;
            // Where the rows on this page end, when Word splits a table that it places on the page.
            double? fragmentBottom = null;
            // The frame around a table in the text keeps this room; a floating table has no such frame.
            double closingRoom = style.Position == null || unboundedFloat || pageBounded ? 0D : style.BreakBorders?.BottomRoom ?? 0D;
            // What such a frame holds beyond the page is lost with it; no other page takes it up.
            double UnboundedDepth() => Math.Max(currentOpts.PageHeight.ToPoints(), remainingRowHeights[0]);
            double TableBaseBottom() => unboundedFloat ? -UnboundedDepth()
                : fragmentBottom.HasValue ? fragmentBottom.Value
                : pageBounded ? 0
                : style.Position?.VerticalAnchor == PdfTableAnchor.Margin ? FootnoteBodyBottom - GetRunningFooterRoom() : FootnoteBodyBottom + closingRoom;
            double TableBottom() => TableBaseBottom() + summaryReserve;
            // The pages after the split hold the table between the edges of their text area.
            void LeaveSplitFragment() {
                if (fragmentBottom == null) return;
                fragmentBottom = null;
                pageBounded = false;
            }
            double ResolveTableMaxContentHeight() => unboundedFloat ? currentOpts.PageHeight.ToPoints() + UnboundedDepth()
                : pageBounded ? currentOpts.PageHeight.ToPoints() : GetFullPageContentHeight() - closingRoom;
            double maxContentHeight = ResolveTableMaxContentHeight();
            bool tableFrameHasBodyContent = y < GetCurrentFramePageStartY() - .001D;
            if (style.Position is { VerticalAnchor: not PdfTableAnchor.Flow, VerticalAlignment: PdfTableVerticalAlignment.Top, UsesWordOutsideEdges: false } capacityPosition && capacityPosition.VerticalOffset.ToPoints() > 0D) {
                // Offset-preserving anchors cannot use space above their resolved top.
                maxContentHeight = Math.Min(maxContentHeight,
                    Math.Max(0, PositionTableY(capacityPosition, maxContentHeight) - TableBottom()));
            }
            string? captionText = string.IsNullOrWhiteSpace(style.Caption) ? null : style.Caption;
            System.Collections.Generic.IReadOnlyList<PdfTextRun>? captionRuns = null;
            System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>>? captionLines = null;
            System.Collections.Generic.List<double>? captionLineHeights = null;
            double captionSize = style.CaptionFontSize?.ToPoints() ?? size;
            double captionLeading = captionSize * 1.25;
            double captionHeight = 0;
            if (captionText != null) {
                var captionFontForWrap = ChooseNormal(currentOpts.DefaultFont);
                captionRuns = new[] { PdfTextRun.Create(captionText, style.CaptionColor, OfficeLength.Points(captionSize)) };
                var captionWrap = WrapRichRunsCore(captionRuns, tableWidth, captionSize, captionFontForWrap, captionLeading, null, DefaultParagraphTabStopWidth, currentOpts, cancellationToken: cancellationToken);
                captionLines = captionWrap.Lines;
                captionLineHeights = captionWrap.LineHeights;
                captionHeight = MeasureRichLinesHeight(captionLineHeights, captionLines.Count, captionLeading);
            }

            double tableContentHeight = (captionLines == null ? 0 : captionHeight + style.CaptionSpacingAfter.ToPoints()) + GetTableRowsHeight(rowHeights, 0, rowHeights.Length, rowGapPx);
            bool hasRepeatableHeader = (repeatHeaderRowCount > 0 || pageSummary?.ContinuationRows.Length > 0) && tb.Rows.Count > headerRowCount;
            double repeatHeaderHeight = 0D;
            for (int header = 0; header < repeatHeaderRowCount; header++)
                repeatHeaderHeight += rowHeights[header] + GetTableRowGapAfter(header, tb.Rows.Count, rowGapPx);
            void ReflowTableForCurrentFrame(int rowIndex = 0, int startLine = 0, bool paddingChanged = false) {
                maxContentHeight = ResolveTableMaxContentHeight();
                double newContentWidth = currentOpts.PageWidth.ToPoints() - currentOpts.MarginLeft.ToPoints() - currentOpts.MarginRight.ToPoints();
                if (paddingChanged && rowIndex > 0 && (style.BreakRow == rowIndex || startLine == 0 && activeColumnFlow == null) &&
                    Math.Abs(contentWidth - newContentWidth) <= 0.001D && spanFlow.ActiveCells.Count == 0 &&
                    GetTableCellLayouts(tb, rowIndex, cols).All(cell => cell.RowSpan <= 1)) {
                    // Border continuation changes only this row's top clearance. The wrapped
                    // text and all other rows retain their measured widths and heights.
                    double previousHeight = rowHeights[rowIndex];
                    double refreshedHeight = MeasurePreparedTableRowSegmentHeight(tb, style, preparedRows,
                        cols, colPixel, colGapPx, rowIndex, 0, rowLineCounts[rowIndex],
                        suppressCellObjects: false, refreshHeight: true);
                    rowHeights[rowIndex] = refreshedHeight;
                    preparedRows.IntrinsicHeights[rowIndex] = refreshedHeight;
                    remainingRowHeights[rowIndex] += refreshedHeight - previousHeight;
                    tableContentHeight += refreshedHeight - previousHeight;
                    tableCornerRadius = ResolveTableCornerRadius(style.CornerRadius.ToPoints(), tableWidth,
                        logicalTopBoundary ? rowHeights[0] : double.PositiveInfinity,
                        logicalBottomBoundary ? rowHeights[rowHeights.Length - 1] : double.PositiveInfinity,
                        colPixel[0], colPixel[colPixel.Length - 1]);
                    return;
                }
                if (!paddingChanged && (activeColumnFlow == null || Math.Abs(contentWidth - newContentWidth) <= 0.001D)) return;
                contentWidth = newContentWidth;
                TableColumnLayout preparedColumns = ResolveTableColumnLayout(tb, currentOpts, style, cols, contentWidth, size, headerRowCount, footerStartRowIndex);
                tableWidth = preparedColumns.Width;
                colPixel = preparedColumns.Widths;
                preparedRows = PrepareFlowTableRows(tb, style, cols, colPixel, colGapPx, rowGapPx, headerRowCount, footerStartRowIndex,
                    preparedRows, rowIndex, startLine, spanFlow: spanFlow);
                rowLines = preparedRows.Lines;
                rowLineCounts = preparedRows.LineCounts;
                rowHeights = preparedRows.Heights;
                rowLeadings = preparedRows.Leadings;
                rowSizes = preparedRows.Sizes;
                rowBold = preparedRows.Bold;
                ApplyResolvedFooterHeights();
                for (int row = rowHeights.Length - 1; row >= 0; row--)
                    remainingRowHeights[row] = rowHeights[row] + GetTableRowGapAfter(row, rowHeights.Length, rowGapPx) + remainingRowHeights[row + 1];
                tableCornerRadius = ResolveTableCornerRadius(style.CornerRadius.ToPoints(), tableWidth,
                    logicalTopBoundary ? rowHeights[0] : double.PositiveInfinity,
                    logicalBottomBoundary ? rowHeights[rowHeights.Length - 1] : double.PositiveInfinity, colPixel[0], colPixel[colPixel.Length - 1]);
                if (captionRuns != null && rowIndex == 0 && startLine == 0) {
                    var wrap = WrapRichRunsCore(captionRuns, tableWidth, captionSize, ChooseNormal(currentOpts.DefaultFont), captionLeading,
                        null, DefaultParagraphTabStopWidth, currentOpts, cancellationToken: cancellationToken);
                    captionLines = wrap.Lines;
                    captionLineHeights = wrap.LineHeights;
                    captionHeight = MeasureRichLinesHeight(captionLineHeights, captionLines.Count, captionLeading);
                }
                tableContentHeight = (captionLines == null ? 0D : captionHeight + style.CaptionSpacingAfter.ToPoints()) + GetTableRowsHeight(rowHeights, 0, rowHeights.Length, rowGapPx);
            }
            int[] viewportRowGroups = GetTableViewportRowGroups(tb, cols);
            // The fragment being drawn starts a page that has too little room for it and its notes.
            bool overlaysPageEnd = false;
            // The top of a frame that a wrapped picture covers, where the table starts below the picture.
            double? clearedFrameTop = null;
            // Returns false, with nothing placed, when Word puts the table on the next page instead.
            bool PlaceTableOnPage(PdfTablePosition position, bool canAdvance = false) {
                y = PositionTableY(position, Math.Min(maxContentHeight, tableContentHeight));
                // Word keeps such a frame on the page, moving it up rather than past the edge.
                if (unboundedFloat) {
                    y = Math.Max(y, Math.Min(tableContentHeight, currentOpts.PageHeight.ToPoints()));
                    return true;
                }
                bool modern = SplitsAtWordTextBottom(position);
                double FirstUnitHeight() => GetRequiredSegmentHeight(0, 0, (!modern || position.VerticalAnchor == PdfTableAnchor.Flow) && !GetTableRowAllowBreakAcrossPages(style, 0));
                WordTablePlacement? Place(bool advance) {
                    double offsetTop = y;
                    y = flowYBeforeTable;
                    try {
                        return PlaceWordTable(position, style, rowHeights, rowGapPx, flowYBeforeTable, FootnoteBodyBottom, MeasureSplitRow, FirstUnitHeight(), advance);
                    } finally { y = offsetTop; }
                }
                double? firstRowMinimum = null;
                double fullHeight = GetFullPageContentHeight();
                WordTablePlacement? placement = Place(canAdvance);
                if (placement is { NextPage: true }) return false;
                if (placement is { } word) {
                    y = word.Top;
                    // Such a row ends with the text area, but its text always shows.
                    if (modern && GetTableRowFixedHeight(style, 0) == null && y - rowHeights[0] < FootnoteBodyBottom - .001D)
                        firstRowMinimum = Math.Max(0D, y - FootnoteBodyBottom);
                    fragmentBottom = word.Bottom;
                }
                // Rows were fitted to the whole page, but those that go on to the next one have only its text area.
                double rowLimit = placement.HasValue ? fullHeight : maxContentHeight;
                double firstRowHeight = rowHeights[0];
                PdfTableStyle fitted = FitSetRowHeightsToPage(tb, style, rowLimit, firstRowMinimum ?? (placement.HasValue ? Math.Max(firstRowHeight, fullHeight) : null));
                if (!ReferenceEquals(fitted, style)) {
                    style = fitted;
                    ReflowTableForCurrentFrame(paddingChanged: true);
                }
                maxContentHeight = rowLimit;
                if (firstRowMinimum.HasValue) fragmentBottom = Math.Min(FootnoteBodyBottom, y - FirstUnitHeight());
                if (placement.HasValue) {
                    // A row that does not fit above this place still has all of the next page's text area.
                    maxContentHeight = Math.Max(fullHeight, y - fragmentBottom!.Value);
                }
                style = FitRowsToPage(tb, style, rowHeights, maxContentHeight);
                repeatHeaderRowCount = GetTableRepeatHeaderRowCount(style);
                hasRepeatableHeader = (repeatHeaderRowCount > 0 || pageSummary?.ContinuationRows.Length > 0) && tb.Rows.Count > headerRowCount;
                repeatHeaderHeight = Enumerable.Range(0, repeatHeaderRowCount).Sum(header => rowHeights[header] + GetTableRowGapAfter(header, tb.Rows.Count, rowGapPx));
                return true;
            }
            if (logicalTopBoundary && style.Position is { } verticalPosition) {
                EarlierTextTable? earlierText = TakeEarlierTextTable(tb);
                bool clearsEarlierText = earlierText is { State: EarlierTextTableState.Clears };
                double textYBeforeTable = flowYBeforeTable;
                if (clearsEarlierText && SplitsAtWordTextBottom(verticalPosition)) flowYBeforeTable = earlierText!.Value.FlowTop;
                if (!clearsEarlierText && (CoversEarlierParagraphs(verticalPosition, GetPrecedingFlowBlock(blockList, blockIndex), xOrigin, tableWidth, tableContentHeight) ||
                    earlierText is { State: EarlierTextTableState.NoRoom } && SplitsAtWordTextBottom(verticalPosition)) ||
                    !PlaceTableOnPage(verticalPosition, canAdvance: IsBelowFrameTop(flowYBeforeTable))) {
                    NewBlockFrame(forcePhysicalPage: true);
                    flowYBeforeTable = y;
                    pageBeforeTable = currentPage;
                    tableFrameHasBodyContent = false;
                    // Margins and alignment can change sides between odd and even pages.
                    xOrigin = PositionTableX(verticalPosition, tableWidth, tb, style) + style.HorizontalOffset.ToPoints();
                    PlaceTableOnPage(verticalPosition);
                }
                if (ReferenceEquals(currentPage, pageBeforeTable) && clearsEarlierText) flowYBeforeTable = textYBeforeTable;
                AvoidFloatingTable(verticalPosition, xOrigin, tableWidth, tableContentHeight);
                double heightOnPage = fragmentBottom is double pageEnd && !SplitsAtWordTextBottom(verticalPosition) ? Math.Min(tableContentHeight, y - pageEnd) : tableContentHeight;
                ClearEarlierTextOfTable(tb, verticalPosition, style, earlierText, xOrigin, tableWidth, heightOnPage, flowYBeforeTable);
            }
            (double[] Tops, double[] Bottoms)? borderOutsets = null;
            double pictureIndent = 0D;
            bool IsBelowFrameTop(double position) => position < (clearedFrameTop ?? GetCurrentFramePageStartY()) - 0.001D;
            void ClearPictures(int rowIndex, int startLine = 0, bool followsRow = false) {
                clearedFrameTop = null;
                if (style.Position != null || rowIndex >= rowHeights.Length || startLine >= rowLineCounts[rowIndex]) return;
                double headers = !followsRow && rowIndex >= headerRowCount && rowIndex > 0 && hasRepeatableHeader ? repeatHeaderHeight : 0D;
                double required = headers + GetRequiredSegmentHeight(rowIndex, startLine, !GetTableRowAllowBreakAcrossPages(style, rowIndex));
                double top = y, left = xOrigin;
                bool atFrameTop = !IsBelowFrameTop(y);
                // An indented table can have a frame of its own, so its indent is measured from the column.
                // Rows after the first keep it, wherever a picture moved the rows above them.
                if (!followsRow) pictureIndent = tb.Alignment == OfficeAlignment.Left ? xOrigin - (activeColumnFlow?.FrameOptions ?? PageAnchorOptions).MarginLeft.ToPoints() : 0D;
                if (!HasPictureExclusions) return;
                Func<RichTextInterval, double> placeBeside = room => tb.Alignment == OfficeAlignment.Left ? room.X + pictureIndent
                    : ResolveTableX(tb.Alignment, style, room.X, room.Width, tableWidth);
                borderOutsets ??= MeasureTableCellBorderFlowOutsets(tb, tb.GetLayoutStyle(currentOpts));
                xOrigin = startLine > 0
                    ? ClearTableOfPictures(xOrigin, tableWidth, required, required, TableBottom(), pictureIndent, placeBeside)
                    : ClearTableRowsOfPictures(xOrigin, tableWidth, rowHeights, borderOutsets.Value, rowGapPx, rowIndex, headers, required,
                        TableBottom(), pictureIndent, startsFragment: !followsRow, placeBeside);
                if (!atFrameTop || y >= top) return;
                if ((tableHasFootnotes || HasPageFootnotes) && !TryReserveTableFragment(rowIndex, startLine,
                    GetRequiredSegmentLineCount(rowIndex, startLine, !GetTableRowAllowBreakAcrossPages(style, rowIndex)), required - headers, commit: false,
                    headers + (rowIndex == tb.Rows.Count - 1 ? GetClosingTextPadding(style.SpacingAfter.ToPoints()) : 0D))) {
                    // The room below the picture holds the row but not its footnote as well.
                    y = top;
                    xOrigin = left;
                    if (TryLayPageOverPictures()) ClearPictures(rowIndex, startLine);
                    return;
                }
                clearedFrameTop = y;
            }
            if (logicalTopBoundary) ClearPictures(0);
            void AdvanceInitialTablePage(bool preserveEmptyPage) => AdvanceInitialTableFrame(preserveEmptyPage, physical: false);
            // An explicit row break moves to the next page, not the next column.
            void AdvanceInitialTableFrame(bool preserveEmptyPage, bool physical) {
                FlushPairedBorders();
                QueueColumnBalanceRemainder(tb, blockList, blockIndex);
                NewPage(preserveEmptyPage: preserveEmptyPage, forcePhysicalPage: physical);
                tableFrameHasBodyContent = false;
                LeaveSplitFragment();
                ReflowTableForCurrentFrame();
                xOrigin = ResolveTableX(tb.Alignment, style, currentOpts.MarginLeft.ToPoints(), contentWidth, tableWidth);
                if (style.Position is { } position) {
                    flowYBeforeTable = y;
                    pageBeforeTable = currentPage;
                    xOrigin = PositionTableX(position, tableWidth, tb, style) + style.HorizontalOffset.ToPoints();
                    PlaceTableOnPage(position);
                }
                ClearPictures(0);
            }
            double tableSpacingBefore = style.Position == null && IsBelowFrameTop(y) ? style.SpacingBefore.ToPoints() : 0D;
            int initialAtomicFootnoteRows = 0;
            double initialAtomicFootnoteAfter = 0D;
            double MaximumContinuationHeight() => GetMaximumTableContinuationFrameHeight(style!, maxContentHeight);
            // A floating table keeps its place. Its notes stand below it and the text, or on the next page.
            double GetFloatingNoteTop(double bottom) => Math.Max(Math.Min(bottom, flowYBeforeTable), FootnoteBodyBottom);
            bool TryReserveTableFragment(int row, int start, int count, double height, bool commit, double extraBottom = 0D) =>
                (!tableHasFootnotes || !commit) && style!.Position != null || !tableHasFootnotes && !HasPageFootnotes ||
                TryReserveFootnotes(tableHasFootnotes ? GetTableRowFootnoteSegments(tb, style, preparedRows, cols,
                    colPixel, colGapPx, rowGapPx, spanFlow, row, start, count, y, height, xOrigin,
                    Math.Max(0D, MaximumContinuationHeight() - repeatHeaderHeight), GetClosingTextPadding(style.SpacingAfter.ToPoints())) : Array.Empty<RichSeg>(),
                    // A line that runs past the end of its page leaves its notes no room there, so they follow on the next page.
                    style!.Position != null ? GetFloatingNoteTop(y - height) : style.FitRowsToPage && (overlaysPageEnd || height > maxContentHeight + .001D) ? Math.Max(y - height, FootnoteBodyBottom) : y - height - extraBottom, commit,
                    mayLeaveNotes: count <= GetRequiredSegmentLineCount(row, start, !GetTableRowAllowBreakAcrossPages(style!, row)));
            bool TryReserveTableGroup(int firstRow, int count, double groupTop, double bodyBottom, bool commit) =>
                (!tableHasFootnotes || !commit) && style!.Position != null || !tableHasFootnotes && !HasPageFootnotes ||
                TryReserveFootnotes(tableHasFootnotes ? GetTableGroupFootnoteSegments(tb, style, preparedRows, cols,
                    colPixel, colGapPx, rowGapPx, spanFlow, firstRow, count, groupTop, xOrigin,
                    Math.Max(0D, MaximumContinuationHeight() - repeatHeaderHeight), GetClosingTextPadding(style.SpacingAfter.ToPoints())) : Array.Empty<RichSeg>(),
                    style!.Position != null ? GetFloatingNoteTop(bodyBottom) : bodyBottom, commit);
            bool ProspectiveFragmentNeedsFootnotes(int row, int start, int count, double height) =>
                HasPageFootnotes || tableHasFootnotes && HasUnscheduledFootnote(GetTableRowFootnoteSegments(tb, style, preparedRows, cols,
                    colPixel, colGapPx, rowGapPx, spanFlow, row, start, count, y, height, xOrigin,
                    Math.Max(0D, MaximumContinuationHeight() - repeatHeaderHeight), GetClosingTextPadding(style.SpacingAfter.ToPoints())));
            void MovePastShortTableFrames(Func<double> requiredHeight, Action<bool> advance, bool searchRunningFrames = true) {
                RunningFrameAdmissionAttempt? runningAdmission = null;
                while (requiredHeight() > maxContentHeight + .001D) {
                    if (requiredHeight() <= MaximumContinuationHeight() + .001D &&
                        MaximumContinuationHeight() > maxContentHeight + .001D) {
                        advance(false);
                        continue;
                    }
                    if (!searchRunningFrames || style.Position != null || !TryAdvanceForRunningContent(ref runningAdmission,
                        requiredHeight(), advance, MaximumContinuationHeight())) break;
                }
            }
            double ContinuationKeepHeight() => tableContentHeight +
                (style.Position == null ? style.SpacingAfter.ToPoints() + GetClosingContainerPadding() : 0D);
            double KeepHeight() => tableSpacingBefore + ContinuationKeepHeight();
            // Rows that start a new page. A later one splits the table, so it can neither stay whole nor move whole
            // with the next block.
            int[] rowPageBreaks = isRunningContent || style.RowPageBreakBefore == null ? Array.Empty<int>()
                : Enumerable.Range(0, tb.Rows.Count).Where(_ => GetTableRowPageBreakBefore(style, _)).ToArray();
            bool splitsAtRowBreak = rowPageBreaks.Any(_ => _ > 0);
            // A later body row that starts a new page ends the fragment, so the rows after this one cannot all share
            // its page.
            bool BreaksAfter(int rowIndex) => rowPageBreaks.Any(_ => _ > rowIndex && _ < footerStartRowIndex);
            // The final body rows are kept with the footer rows below them, so a break at a footer row ends that group too.
            bool SplitsFinalRows(int rowIndex) => rowPageBreaks.Any(_ => _ > rowIndex);
            void AdmitKeptTableFrame() {
                if (!style.KeepTogether || splitsAtRowBreak) return;
                void AdvanceKeptTable(bool preserve) { AdvanceInitialTablePage(preserve); tableSpacingBefore = 0D; }
                MovePastShortTableFrames(ContinuationKeepHeight, AdvanceKeptTable);
                // Judge a kept table by its destination frame, where spacing before no longer
                // applies. That frame can still be short, so later running frames stay searchable.
                while (style.Position == null && clearedFrameTop == null && ShouldAdvanceForBlockHeight(KeepHeight())) {
                    AdvanceKeptTable(preserve: false);
                    MovePastShortTableFrames(ContinuationKeepHeight, AdvanceKeptTable);
                }
                if (KeepHeight() > maxContentHeight + .001D)
                    throw new ArgumentException("Table height exceeds the available page content height.");
            }
            void NewInitialTablePage(bool physical = false) {
                AdvanceInitialTableFrame(preserveEmptyPage: false, physical);
                tableSpacingBefore = 0D;
                // Every unpainted normal move must preserve the whole kept table,
                // even when KeepWithNext or another prepaint rule caused it.
                if (style.Position == null) AdmitKeptTableFrame();
            }
            // A first row that starts a new page takes the whole table there, unless nothing is above it on the page
            // yet. The top of a later column still has the earlier columns above it.
            if (logicalTopBoundary && !skipInitialHeaderRows && !isRunningContent && GetTableRowPageBreakBefore(style, 0) &&
                (IsBelowFrameTop(style.Position == null ? y : flowYBeforeTable) ||
                    activeColumnFlow is { ColumnIndex: > 0 }))
                NewInitialTablePage(physical: true);
            if (style.KeepTogether && !splitsAtRowBreak) {
                AdmitKeptTableFrame();
                double keepHeight = KeepHeight();

                double GroupTop() => y - tableSpacingBefore - (captionLines == null ? 0D : captionHeight + style.CaptionSpacingAfter.ToPoints());
                if ((IsBelowFrameTop(y) || HasPageFootnotes) &&
                    (y - keepHeight < TableBottom() || !TryReserveTableGroup(0, tb.Rows.Count, GroupTop(), y - keepHeight, commit: false))) {
                    NewInitialTablePage();
                    tableSpacingBefore = 0D;
                    keepHeight = KeepHeight();
                }
                while (!TryReserveTableGroup(0, tb.Rows.Count, GroupTop(), y - keepHeight, commit: false) && HasPageFootnotes) {
                    NewInitialTablePage();
                    tableSpacingBefore = 0D;
                    keepHeight = KeepHeight();
                }
                if (!TryReserveTableGroup(0, tb.Rows.Count, GroupTop(), y - keepHeight, commit: false))
                    throw new ArgumentException("The kept table and its footnotes cannot fit within one page content frame.");
                initialAtomicFootnoteRows = tb.Rows.Count;
                initialAtomicFootnoteAfter = style.SpacingAfter.ToPoints();
            }

            double keepFinalRowsWithNextHeight = 0D;
            if (style.KeepWithNext && nextBlock != null && style.Position == null && !splitsAtRowBreak) {
                double tableHeight = tableSpacingBefore + tableContentHeight + (style.Position == null ? style.SpacingAfter.ToPoints() : 0D);
                bool restoresFlow = RestoresMeasuredTableFlow(style, tableHeight, y - TableBottom());
                // The text after a table that takes no room goes on above it when a picture moved the table down.
                double raised = restoresFlow && ReferenceEquals(currentPage, pageBeforeTable) ? flowYBeforeTable - y : 0D;
                y += raised;
                double nextHeight = MeasureKeepWithNextChainHeight(blockList, blockIndex + 1, currentOpts.MarginLeft.ToPoints(), width,
                    currentOpts.DefaultFontSize.ToPoints(), restoresFlow ? 0D : tableHeight);
                y -= raised;
                double keepHeight = restoresFlow ? Math.Max(tableHeight, nextHeight - raised) : tableHeight + nextHeight;
                double groupTop = y - tableSpacingBefore - (captionLines == null ? 0D : captionHeight + style.CaptionSpacingAfter.ToPoints());
                // A table that can split keeps only its final rows with the following block, as Word does,
                // instead of leaving the current page empty by moving the whole table.
                int bodyRowCount = Math.Max(0, footerStartRowIndex - headerRowCount);
                // A following block that keeps together moves as a whole, so the final rows must travel with all of it.
                double wholeNextHeight = nextHeight;
                if (!restoresFlow && KeepsTogetherAsWhole(nextBlock) &&
                    MeasureWholeBlockHeight(nextBlock, currentOpts.MarginLeft.ToPoints(), width, currentOpts.DefaultFontSize.ToPoints()) is double measuredNext)
                    wholeNextHeight = Math.Max(nextHeight, measuredNext);
                bool splitKeepsFinalRows = !style.KeepTogether && !restoresFlow && nextHeight > 0.001 &&
                    style.MinimumBodyRowsOnLastPage > 0 &&
                    bodyRowCount >= style.MinimumBodyRowsOnFirstPage + style.MinimumBodyRowsOnLastPage &&
                    tableHeight <= y - TableBottom() + 0.001 && y - (tableHeight + wholeNextHeight) < TableBottom() &&
                    !tableHasFootnotes && !HasPageFootnotes;
                if (splitKeepsFinalRows) keepFinalRowsWithNextHeight = style.SpacingAfter.ToPoints() + wholeNextHeight;
                if (!splitKeepsFinalRows && nextHeight > 0.001 && tableHeight <= maxContentHeight + 0.001 && keepHeight <= maxContentHeight + 0.001 &&
                    (IsBelowFrameTop(y) || HasPageFootnotes) &&
                    (y - keepHeight < TableBottom() || !TryReserveTableGroup(0, tb.Rows.Count, groupTop, y - keepHeight, commit: false))) {
                    NewInitialTablePage();
                    tableSpacingBefore = 0D;
                    tableHeight = tableContentHeight + style.SpacingAfter.ToPoints();
                    restoresFlow = RestoresMeasuredTableFlow(style, tableHeight, y - TableBottom());
                    nextHeight = MeasureKeepWithNextChainHeight(blockList, blockIndex + 1, currentOpts.MarginLeft.ToPoints(), width,
                        currentOpts.DefaultFontSize.ToPoints(), restoresFlow ? 0D : tableHeight);
                    keepHeight = restoresFlow ? Math.Max(tableHeight, nextHeight) : tableHeight + nextHeight;
                    groupTop = y - (captionLines == null ? 0D : captionHeight + style.CaptionSpacingAfter.ToPoints());
                }
                if (nextHeight > .001D && keepHeight <= y - TableBottom() + .001D &&
                    TryReserveTableGroup(0, tb.Rows.Count, groupTop, y - keepHeight, commit: false)) {
                    initialAtomicFootnoteRows = tb.Rows.Count;
                    initialAtomicFootnoteAfter = Math.Max(initialAtomicFootnoteAfter, style.SpacingAfter.ToPoints() + nextHeight);
                }
            }

            if (style.KeepWithNext && nextBlock != null && style.Position != null && !splitsAtRowBreak) {
                double anchoredY = y;
                double keepHeight;
                try {
                    y = flowYBeforeTable;
                    keepHeight = MeasureKeepWithNextChainHeight(blockList, blockIndex, currentOpts.MarginLeft.ToPoints(), width, currentOpts.DefaultFontSize.ToPoints(), 0);
                } finally { y = anchoredY; }
                if (keepHeight <= GetFullPageContentHeight() + 0.001 && IsBelowFrameTop(flowYBeforeTable) &&
                    flowYBeforeTable - keepHeight < currentOpts.MarginBottom.ToPoints()) NewInitialTablePage();
            }

            int minimumFirstPageBodyRows = Math.Min(
                style.MinimumBodyRowsOnFirstPage,
                Math.Max(0, footerStartRowIndex - headerRowCount));
            if (splitsAtRowBreak)
                minimumFirstPageBodyRows = Math.Max(0,
                    GetTableRowsBeforePageBreak(style, 0, headerRowCount + minimumFirstPageBodyRows) - headerRowCount);
            bool keepHeaderWithFragment = KeepsRepeatedHeaderWithFirstBodyFragment(style, tb.Rows.Count);
            if (!skipInitialHeaderRows && (minimumFirstPageBodyRows > 0 || keepHeaderWithFragment)) {
                int firstPageRowCount = headerRowCount + minimumFirstPageBodyRows;
                double FirstPageGroupHeight() {
                    double prefix = tableSpacingBefore +
                        (captionLines == null ? 0D : captionHeight + style.CaptionSpacingAfter.ToPoints());
                    double rowsHeight = GetTableRowsHeight(rowHeights, 0, firstPageRowCount, rowGapPx);
                    if (!keepHeaderWithFragment) return prefix + rowsHeight;
                    double capacity = MaximumContinuationHeight();
                    double fragmentGroup = MeasureTableHeaderFirstBodyHeight(style, rowHeights, rowGapPx,
                        row => MeasureTableFirstBodyPlacementHeight(tb, style, preparedRows, cols, colPixel, colGapPx, row, capacity));
                    // Whole preferred rows that cannot share one frame give way to the header and the body row's first
                    // fragment. A new frame drops the table's spacing before, so it does not count against capacity.
                    if (minimumFirstPageBodyRows == 0 || prefix - tableSpacingBefore + rowsHeight > capacity + 0.001D) {
                        firstPageRowCount = headerRowCount;
                        rowsHeight = 0D;
                    }
                    return prefix + Math.Max(rowsHeight, fragmentGroup);
                }
                double firstPageGroupHeight = FirstPageGroupHeight();
                // The group moves only when it fits a fresh frame, where the spacing before is dropped.
                if (firstPageGroupHeight - tableSpacingBefore <= MaximumContinuationHeight() + 0.001D &&
                    (y - firstPageGroupHeight < TableBottom() || !TryReserveTableGroup(0, firstPageRowCount,
                        y - tableSpacingBefore - (captionLines == null ? 0D : captionHeight + style.CaptionSpacingAfter.ToPoints()),
                        y - firstPageGroupHeight, commit: false)) &&
                    (IsBelowFrameTop(y) || HasPageFootnotes || MaximumContinuationHeight() > maxContentHeight + 0.001D)) {
                    NewInitialTablePage();
                    tableSpacingBefore = 0D;
                    // This row-count preference is best effort; mandatory row/fragment
                    // admission below owns the running-variant search and its cycle.
                    MovePastShortTableFrames(FirstPageGroupHeight, AdvanceInitialTablePage, searchRunningFrames: false);
                    firstPageGroupHeight = FirstPageGroupHeight();
                }
                double groupTop = y - tableSpacingBefore - (captionLines == null ? 0D : captionHeight + style.CaptionSpacingAfter.ToPoints());
                while (firstPageGroupHeight <= maxContentHeight + .001D && HasPageFootnotes &&
                    !TryReserveTableGroup(0, firstPageRowCount, groupTop, y - firstPageGroupHeight, commit: false)) {
                    NewInitialTablePage();
                    tableSpacingBefore = 0D;
                    firstPageGroupHeight = FirstPageGroupHeight();
                    groupTop = y - (captionLines == null ? 0D : captionHeight + style.CaptionSpacingAfter.ToPoints());
                }
                if (firstPageGroupHeight <= y - TableBottom() + .001D &&
                    TryReserveTableGroup(0, firstPageRowCount, groupTop, y - firstPageGroupHeight, commit: false))
                    initialAtomicFootnoteRows = Math.Max(initialAtomicFootnoteRows, firstPageRowCount);
            }

            if (tableSpacingBefore > 0) {
                if (IsBelowFrameTop(y) && y - tableSpacingBefore < TableBottom()) {
                    NewInitialTablePage();
                    tableSpacingBefore = 0D;
                }

                y -= tableSpacingBefore;
            }

            if (initialAtomicFootnoteRows > 0) {
                double groupTop = y - (captionLines == null ? 0D : captionHeight + style.CaptionSpacingAfter.ToPoints());
                double bottom = groupTop - GetTableRowsHeight(rowHeights, 0, initialAtomicFootnoteRows, rowGapPx) -
                    initialAtomicFootnoteAfter;
                if (TryReserveTableGroup(0, initialAtomicFootnoteRows, groupTop, bottom, commit: true)) {
                    // All notes of the group are on this page.
                } else if (style.FitRowsToPage || style.Position != null) {
                    LeaveFootnotesToNextPage(GetTableGroupFootnoteSegments(tb, style, preparedRows, cols, colPixel, colGapPx, rowGapPx, spanFlow,
                        0, initialAtomicFootnoteRows, groupTop, xOrigin, Math.Max(0D, MaximumContinuationHeight() - repeatHeaderHeight), GetClosingTextPadding(style.SpacingAfter.ToPoints())));
                    ReportFootnotesOnLaterPage(xOrigin, groupTop, width, groupTop - bottom);
                } else throw new ArgumentException("The admitted table row group and its footnotes cannot fit within one page content frame.");
            }

            int? tableStructureElementIndex = null;
            LayoutResult.Page? tableStructurePage = null;
            int? EnsureTableStructureElement() {
                if (!emitGeneratedStructure || currentPage == null) {
                    return null;
                }

                if (!ReferenceEquals(tableStructurePage, currentPage)) {
                    tableStructurePage = currentPage;
                    tableStructureElementIndex = RegisterStructureContainer("Table", alternativeText: style!.AltText);
                }

                return tableStructureElementIndex;
            }

            if (captionRuns != null && captionLines != null && captionLineHeights != null) {
                double CaptionAndFirstRowHeight() => captionHeight + style.CaptionSpacingAfter.ToPoints() + (rowHeights.Length > 0 ? rowHeights[0] : 0D);
                MovePastShortTableFrames(CaptionAndFirstRowHeight, AdvanceInitialTablePage);
                if (CaptionAndFirstRowHeight() > maxContentHeight + 0.001D)
                    throw new ArgumentException("Table caption and first row exceed the available page content height.");
                var captionFont = ChooseNormal(currentOpts.DefaultFont);
                double firstRowHeight = rowHeights.Length > 0 ? rowHeights[0] : 0;
                double captionAndFirstRowHeight = captionHeight + style.CaptionSpacingAfter.ToPoints() + firstRowHeight;
                if (IsBelowFrameTop(y) &&
                    y - Math.Min(captionAndFirstRowHeight, maxContentHeight) < TableBottom()) {
                    NewInitialTablePage();
                }

                int? captionMarkedContentId = RegisterTextStructureElement("Caption", EnsureTableStructureElement());
                MarkRichFonts(captionRuns);
                if (style!.Position == null) RecordFlowPlacement(y);
                else ResolveFloatingBookmarks(y);
                WriteRichParagraph(sb, new RichParagraphBlock(captionRuns, style.CaptionAlignment, style.CaptionColor).InheritRightToLeft(style.IsRightToLeft), captionLines, captionLineHeights, currentOpts, FirstTextBaselineFromTop(captionFont, captionSize, y), captionSize, captionLeading, currentPage!.Annotations, xOrigin, tableWidth, structureType: "Caption", markedContentId: captionMarkedContentId, structurePage: currentPage, suppressInlineAccessibility: _suppressCanvasAccessibilityWrappers);
                if (style.Position is { } captionPosition)
                    ReserveFloatingTable(captionPosition, xOrigin, y, tableWidth, captionHeight + style.CaptionSpacingAfter.ToPoints(), tb, style, flowYBeforeTable);
                y -= captionHeight + style.CaptionSpacingAfter.ToPoints();
            }

            if (TableUsesBold(style, tb.Rows.Count, headerRowCount, footerStartRowIndex)) {
                currentPage!.UsedBold = true;
                usedBold = true;
            }

            bool ShouldBreakBefore(double rowHeight) =>
                (y < GetCurrentFramePageStartY() - 0.001 || HasPageFootnotes || fragmentBottom.HasValue) &&
                y - rowHeight < TableBottom() &&
                rowHeight <= maxContentHeight;

            bool CanRepeatHeaderWithSegment(int rowIndex, int startLine, bool requireWholeRow) =>
                hasRepeatableHeader &&
                rowIndex >= headerRowCount &&
                repeatHeaderHeight + GetRequiredSegmentHeight(rowIndex, startLine, requireWholeRow) <= y - TableBottom() + 0.001 &&
                (requireWholeRow || HasLegalFragmentBelowHeaders(rowIndex, startLine));

            // Word leaves the repeated headers out on a page where the row could not go on below them without breaking its paragraph rules.
            bool HasLegalFragmentBelowHeaders(int rowIndex, int startLine) {
                if (rowLineCounts[rowIndex] - startLine <= 1 || TableRowHasViewport(tb, rowIndex, cols) || !GetTableRowAllowBreakAcrossPages(style, rowIndex)) return true;
                double available = GetRowFragmentRoom(rowIndex) - repeatHeaderHeight;
                return TryGetAlignedTableRowCells(tb, style, preparedRows, spanFlow, cols, colPixel, colGapPx, rowIndex, startLine, available,
                        MaximumContinuationHeight(), activeColumnFlow?.Options.BalanceTableRowLines == true, out _, out _) ||
                    GetPreparedTableRowSegmentLineCountThatFits(tb, style, preparedRows, cols, colPixel, colGapPx, rowIndex, startLine, available,
                        MaximumContinuationHeight(), canMoveToNextFrame: true, spanFlow: spanFlow) > 0;
            }

            void ApplyTablePageContinuationSpacing(double requiredFirstSegmentHeight, int rowIndex, int startLine,
                bool requireWholeRow, bool continuingSpanTail) {
                double spacing = style.PageContinuationSpacingBefore.ToPoints();
                if (spacing <= 0D || IsBelowFrameTop(y)) {
                    return;
                }

                double available = y - TableBottom();
                if (tableHasFootnotes) {
                    double headers = hasRepeatableHeader && rowIndex >= headerRowCount ? repeatHeaderHeight : 0D;
                    int count = continuingSpanTail ? 0 : GetRequiredSegmentLineCount(rowIndex, startLine, requireWholeRow);
                    double fragmentHeight = Math.Max(0D, requiredFirstSegmentHeight - headers);
                    IEnumerable<RichSeg> references = GetTableRowFootnoteSegments(tb, style, preparedRows, cols,
                        colPixel, colGapPx, rowGapPx, spanFlow, rowIndex, startLine, count, y - headers, fragmentHeight,
                        xOrigin, Math.Max(0D, MaximumContinuationHeight() - repeatHeaderHeight), GetClosingTextPadding(style.SpacingAfter.ToPoints()));
                    if (!TryReserveFootnotes(references, y - requiredFirstSegmentHeight, commit: false, out double reservedHeight))
                        return;
                    available -= Math.Max(0D, reservedHeight - (FootnoteBodyBottom - currentOpts.MarginBottom.ToPoints()));
                }
                double spacingThatFits = Math.Min(spacing, Math.Max(0D, available - requiredFirstSegmentHeight));
                if (spacingThatFits > 0.001D) {
                    y -= spacingThatFits;
                }
            }

            int GetRequiredSegmentLineCount(int rowIndex, int startLine, bool requireWholeRow) {
                int remaining = rowLineCounts[rowIndex] - startLine;
                if (requireWholeRow) return remaining;
                IReadOnlyList<TableCellLayout> cells = GetTableCellLayouts(tb, rowIndex, cols);
                for (int count = 1; count <= remaining; count++) {
                    if (IsTableRowFragmentBoundaryAllowed(rowLines[rowIndex], cells, startLine, count,
                        MaximumContinuationHeight(), requireDefaultFirstFragment: startLine == 0)) return count;
                }
                return remaining;
            }
            double GetRequiredSegmentHeight(int rowIndex, int startLine, bool requireWholeRow) {
                if (requireWholeRow) return GetTableViewportPlacementHeight(viewportRowGroups, rowHeights, rowIndex, rowGapPx);
                if (tableHasFootnotes || HasPageFootnotes) {
                    int legalCount = GetRequiredSegmentLineCount(rowIndex, startLine, false);
                    double legalHeight = MeasureTableRowSegmentHeight(rowIndex, startLine, legalCount, suppressCellObjects: false);
                    if (ProspectiveFragmentNeedsFootnotes(rowIndex, startLine, legalCount, legalHeight)) return legalHeight;
                }
                return MeasureTableRowSegmentHeight(rowIndex, startLine, 1, suppressCellObjects: false);
            }

            double GetTableContinuationRequiredHeight(int rowIndex, int startLine, bool requireWholeRow) {
                double rowRequiredHeight = GetRequiredSegmentHeight(rowIndex, startLine, requireWholeRow);
                if (hasRepeatableHeader && rowIndex >= headerRowCount) {
                    rowRequiredHeight += repeatHeaderHeight;
                }

                return rowRequiredHeight;
            }

            void DrawRepeatHeaders() {
                for (int headerIndex = 0; headerIndex < repeatHeaderRowCount; headerIndex++) {
                    DrawTableRow(headerIndex, renderAsHeader: true, suppressCellObjects: true);
                }
                if (pageSummary?.PendingContinuation is { } continuation) {
                    pageSummary.PendingContinuation = null;
                    PaintTableSummaryRows(continuation, colPixel, tableWidth, rowGapPx, xOrigin, EnsureTableStructureElement(),
                        ref pairedBorders, logicalBottomBoundary: false);
                    y -= rowGapPx;
                }
            }

            // With page summaries, a splittable row continues under the repeated headers and brought-forward rows
            // instead of dropping them to start the row whole.
            bool SummaryRowSplitsUnderHeaders(int rowIndex) => pageSummary != null && rowIndex >= headerRowCount &&
                rowIndex < footerStartRowIndex && GetTableRowAllowBreakAcrossPages(style, rowIndex) &&
                rowLineCounts[rowIndex] > 1 && !TableRowHasViewport(tb, rowIndex, cols);

            PreparedTableSummaryRows? PrepareSummaryRows(TableSummaryRowKind kind, TableAggregateTotal[] page) =>
                PrepareTableSummaryRows(pageSummary!, kind, page, style, cols, colPixel, rowGapPx);

            // Reserves room for the page footer rows that close the fragment holding rowIndex. The rows are measured
            // with the values they would show, so drawing them never changes which rows fit on the page.
            void UpdateSummaryReserve(int rowIndex) {
                summaryReserve = 0D;
                if (pageSummary == null || pageSummary.PageFooterRows.Length == 0 || !pageSummary.IsBodyRow(rowIndex)) return;
                double available = y - TableBaseBottom();
                bool counted = pageSummary.IsCounted(rowIndex);
                // A later body row that starts a new page ends this fragment, so it is not the final one.
                if (!HasPageFootnotes && keepFinalRowsWithNextHeight <= 0D && !BreaksAfter(rowIndex)) {
                    // When the rest of the table and its closing footer fit here, this is the final fragment.
                    double bodyRemainder = remainingRowHeights[rowIndex] - remainingRowHeights[footerStartRowIndex];
                    if (bodyRemainder <= available + .001D) {
                        double finalHeight = PrepareSummaryRows(TableSummaryRowKind.FinalFooter,
                            pageSummary.PageWithRemainder(counted ? rowIndex + 1 : rowIndex))?.Height ?? 0D;
                        if (bodyRemainder + finalHeight + GetClosingTextPadding(style.SpacingAfter.ToPoints()) <= available + .001D) return;
                    }
                }
                double reserve = PrepareSummaryRows(TableSummaryRowKind.PageFooter, pageSummary.PageWith(rowIndex))!.Height;
                // If this row moves to the next page, the footer shows the totals without it.
                if (pageSummary.FragmentHasBodyRows && !counted)
                    reserve = Math.Max(reserve, PrepareSummaryRows(TableSummaryRowKind.PageFooter, pageSummary.Page)!.Height);
                bool canSplit = GetTableRowAllowBreakAcrossPages(style, rowIndex) && rowLineCounts[rowIndex] > 1 &&
                    !TableRowHasViewport(tb, rowIndex, cols);
                // A row that can never share a page with the footer is placed anyway; that page omits its footer.
                if (!canSplit && rowHeights[rowIndex] + reserve > maxContentHeight - repeatHeaderHeight + .001D) reserve = 0D;
                summaryReserve = reserve;
            }

            void CloseSummaryFragment() {
                if (pageSummary == null) return;
                summaryReserve = 0D;
                pageSummary.PendingContinuation = null;
                if (pageSummary.FragmentHasBodyRows &&
                    PrepareSummaryRows(TableSummaryRowKind.PageFooter, pageSummary.Page) is { } footer &&
                    footer.Height <= y - TableBaseBottom() + .001D) {
                    PaintTableSummaryRows(footer, colPixel, tableWidth, rowGapPx, xOrigin, EnsureTableStructureElement(),
                        ref pairedBorders, logicalBottomBoundary: true);
                }
                pageSummary.ClosePage();
            }

            void DrawSummaryFinalFooter(int rowIndex) {
                summaryReserve = 0D;
                if (PrepareSummaryRows(TableSummaryRowKind.FinalFooter, pageSummary!.Page) is not { } footer) return;
                double closing = GetClosingTextPadding(style.SpacingAfter.ToPoints());
                if (footer.Height + closing > maxContentHeight + .001D)
                    throw new ArgumentException("Table footer rows exceed the available page content height.");
                if (footer.Height + closing > y - TableBottom() + .001D && IsBelowFrameTop(y)) {
                    NewTablePage(rowIndex, requireWholeRow: true);
                    summaryReserve = 0D;
                    footer = PrepareSummaryRows(TableSummaryRowKind.FinalFooter, pageSummary.Page)!;
                }
                if (style.Position == null) RecordFlowPlacement(y);
                tableFrameHasBodyContent = true;
                PaintTableSummaryRows(footer, colPixel, tableWidth, rowGapPx, xOrigin, EnsureTableStructureElement(),
                    ref pairedBorders, logicalBottomBoundary: true);
                RecordTableFrameContentBottom(tb, y);
            }

            void FlushPairedBorders(int? closingRow = null) {
                collapsedBorders?.Flush(sb, closingRow);
                if (pairedBorders != null) {
                    sb.Append(pairedBorders);
                    pairedBorders.Clear();
                }
                FlushTableLines();
            }

            // With physical, the first advance goes to the next page rather than the next column, as an explicit
            // row break needs.
            void NewTablePage(int rowIndex, int startLine = 0, bool requireWholeRow = false, bool continuingSpanTail = false,
                bool preserveEmptyPage = false, bool admitRunningFrame = true, bool physical = false) {
                void AdvanceTableFrame(bool preserve) => AdvanceTableFrameTo(preserve, forcePhysicalPage: false);
                void AdvanceTableFrameTo(bool preserve, bool forcePhysicalPage) {
                    int? fragmentTable = spanFlow.ActiveCells.Any(span => span.Height > .001D) ? EnsureTableStructureElement() : tableStructureElementIndex;
                    FlushTableSpanFragments(tb, style, spanFlow, preparedRows, colPixel, colGapPx, rowGapPx, xOrigin, fragmentTable, ref pairedBorders,
                        cornerRadius: tableCornerRadius, fullFrameHeight: Math.Max(0D, MaximumContinuationHeight() - repeatHeaderHeight), logicalTopBoundary: logicalTopBoundary, logicalBottomBoundary: logicalBottomBoundary,
                        closingPadding: GetClosingTextPadding(style.SpacingAfter.ToPoints()), collapsedBorders: collapsedBorders);
                    CloseSummaryFragment();
                    int lastRow = startLine > 0 || continuingSpanTail ? rowIndex : rowIndex - 1;
                    FlushPairedBorders(lastRow >= 0 ? lastRow : null);
                    PrepareTableFrameContinuation(tb, rowIndex);
                    if (CanQueueColumnBalanceRemainder(blockList)) {
                        ColumnFlowScope scope = activeColumnFlow!;
                        QueueColumnBalanceRemainder(MeasurePreparedTableColumnBalanceUnits(tb, style, preparedRows, cols, colPixel, rowGapPx,
                            MaximumContinuationHeight(), scope.Options.BalanceTableRowLines,
                            rowIndex, startLine), tb, blockList, blockIndex);
                    }
                    NewPage(preserveEmptyPage: preserve, forcePhysicalPage: forcePhysicalPage);
                    tableFrameHasBodyContent = false;
                    LeaveSplitFragment();
                    PdfTableStyle continuationStyle = PrepareTableBorderContinuation(tb, style, rowIndex, startLine);
                    bool paddingChanged = !ReferenceEquals(style, continuationStyle);
                    style = continuationStyle;
                    ReflowTableForCurrentFrame(rowIndex, startLine, paddingChanged);
                    ReserveTableSpanRemainder(spanFlow, style, preparedRows, colPixel, colGapPx, rowIndex, Math.Max(0D, maxContentHeight - (hasRepeatableHeader && rowIndex >= headerRowCount ? repeatHeaderHeight : 0D)));
                    repeatHeaderHeight = 0D;
                    for (int header = 0; header < repeatHeaderRowCount; header++)
                        repeatHeaderHeight += rowHeights[header] + GetTableRowGapAfter(header, tb.Rows.Count, rowGapPx);
                    if (pageSummary is { HasRowsBefore: true } && rowIndex >= headerRowCount &&
                        PrepareSummaryRows(TableSummaryRowKind.Continuation, pageSummary.Page) is { } continuation) {
                        pageSummary.PendingContinuation = continuation;
                        repeatHeaderHeight += continuation.Height + rowGapPx;
                    }
                    xOrigin = ResolveTableX(tb.Alignment, style, currentOpts.MarginLeft.ToPoints(), contentWidth, tableWidth);
                    if (style.Position is { } continuationPosition) {
                        flowYBeforeTable = y;
                        pageBeforeTable = currentPage;
                        xOrigin = PositionTableX(continuationPosition, tableWidth, tb, style) + style.HorizontalOffset.ToPoints();
                        double continuationHeight = remainingRowHeights[rowIndex];
                        if (startLine > 0)
                            continuationHeight += MeasureTableRowSegmentHeight(rowIndex, startLine, rowLineCounts[rowIndex] - startLine, suppressCellObjects: false) - rowHeights[rowIndex];
                        if (hasRepeatableHeader && rowIndex >= headerRowCount) continuationHeight += repeatHeaderHeight;
                        // A Word table that split goes on from the top of the next text area.
                        if (continuationPosition.UsesWordOutsideEdges ? rowIndex == 0 && startLine == 0
                            : continuationPosition.VerticalAnchor != PdfTableAnchor.Page)
                            y = PositionTableY(continuationPosition, Math.Min(maxContentHeight, continuationHeight));
                        else if (continuationPosition.UsesWordOutsideEdges)
                            y -= style.BreakRow == rowIndex ? style.BreakBorders!.TopOutsets[rowIndex] : continuationPosition.BorderOutsets.Top;
                    }
                    ClearPictures(rowIndex, startLine);
                }
                double RequiredContinuationHeight() => continuingSpanTail
                        ? MeasureTableSpanRemainderHeight(spanFlow, style, preparedRows, colPixel, colGapPx, rowIndex,
                            minimumFragmentFrameHeight: Math.Max(0D, maxContentHeight - repeatHeaderHeight -
                                (rowIndex == tb.Rows.Count - 1 ? GetClosingTextPadding(style.SpacingAfter.ToPoints()) : 0D))) +
                            (hasRepeatableHeader && rowIndex >= headerRowCount ? repeatHeaderHeight : 0D)
                        : GetTableContinuationRequiredHeight(rowIndex, startLine, requireWholeRow);
                double RequiredBodyFragmentHeight() {
                    if (continuingSpanTail)
                        return MeasureTableSpanRemainderHeight(spanFlow, style, preparedRows, colPixel, colGapPx, rowIndex,
                            minimumFragmentFrameHeight: Math.Max(0D, maxContentHeight -
                                (rowIndex == tb.Rows.Count - 1 ? GetClosingTextPadding(style.SpacingAfter.ToPoints()) : 0D)));
                    bool wholeRowRequired = !GetTableRowAllowBreakAcrossPages(style, rowIndex) ||
                        viewportRowGroups[rowIndex] >= rowIndex;
                    return GetRequiredSegmentHeight(rowIndex, startLine, wholeRowRequired);
                }
                AdvanceTableFrameTo(preserveEmptyPage, physical);
                // Admit only mandatory body content. Repeated headers and a
                // whole splittable row remain optional if this frame is shorter.
                // An outer row admission owns its own cycle search when present.
                if (admitRunningFrame) MovePastShortTableFrames(RequiredBodyFragmentHeight, AdvanceTableFrame);
                double requiredHeight = RequiredContinuationHeight();
                ApplyTablePageContinuationSpacing(requiredHeight, rowIndex, startLine, requireWholeRow, continuingSpanTail);
                if (continuingSpanTail ? hasRepeatableHeader && rowIndex >= headerRowCount && requiredHeight <= y - TableBottom() + .001D
                    : CanRepeatHeaderWithSegment(rowIndex, startLine, requireWholeRow && !SummaryRowSplitsUnderHeaders(rowIndex))) {
                    DrawRepeatHeaders();
                }
                if (pageSummary != null) {
                    pageSummary.PendingContinuation = null;
                    UpdateSummaryReserve(rowIndex);
                }
            }

            // The height the page's last row takes in the room left for it when it splits, or 0 when it moves whole.
            double MeasureSplitRow(int rowIndex, double available) {
                if (rowIndex < repeatHeaderRowCount || rowLineCounts[rowIndex] <= 1 || TableRowHasViewport(tb, rowIndex, cols) ||
                    !GetTableRowAllowBreakAcrossPages(style, rowIndex)) return 0D;
                PreparedFlowTableRows rows = PreviewOwnCellBreaks(rowIndex, available) ?? preparedRows;
                int lines = GetPreparedTableRowSegmentLineCountThatFits(tb, style, rows, cols, colPixel, colGapPx,
                    rowIndex, 0, available, maxContentHeight, canMoveToNextFrame: true, requireDefaultFirstFragment: true, spanFlow: spanFlow);
                return lines > 0 ? MeasurePreparedTableRowSegmentHeight(tb, style, rows, cols, colPixel, colGapPx,
                    rowIndex, 0, lines, suppressCellObjects: false) : 0D;
            }

            // The row as it splits when every cell breaks on its own, or null when the cells keep one boundary.
            PreparedFlowTableRows? PreviewOwnCellBreaks(int rowIndex, double available) {
                if (!TryGetAlignedTableRowCells(tb, style, preparedRows, spanFlow, cols, colPixel, colGapPx, rowIndex, 0, available,
                        MaximumContinuationHeight(), activeColumnFlow?.Options.BalanceTableRowLines == true,
                        out TableCellTextLayout[]? aligned, out int lineCount)) return null;
                PreparedFlowTableRows rows = preparedRows.WithIndependentHeights();
                rows.Lines[rowIndex] = aligned!;
                rows.LineCounts[rowIndex] = lineCount;
                return rows;
            }

            double MeasureTableRowSegmentHeight(int rowIndex, int startLine, int lineCount, bool suppressCellObjects) =>
                MeasurePreparedTableRowSegmentHeight(tb, style, preparedRows, cols, colPixel, colGapPx,
                    rowIndex, startLine, lineCount, suppressCellObjects);

            // A frame holding only repeated header rows has nothing to move to the next frame: moving there would
            // repeat the headers again, so the fragment's paragraph rules relax as on an empty frame.
            int GetTableRowSegmentLineCountThatFits(int rowIndex, int startLine, double available,
                bool requireDefaultFirstFragment = false, bool? canMoveToNextFrame = null) {
                int take = GetPreparedTableRowSegmentLineCountThatFits(tb, style, preparedRows, cols, colPixel, colGapPx,
                    rowIndex, startLine, available, MaximumContinuationHeight(),
                    (canMoveToNextFrame ?? tableFrameHasBodyContent) ||
                        MaximumContinuationHeight() > maxContentHeight + 0.001D, requireDefaultFirstFragment, spanFlow: spanFlow);
                double finalClosing = rowIndex == tb.Rows.Count - 1 && startLine + take == rowLineCounts[rowIndex]
                    ? GetClosingTextPadding(style.SpacingAfter.ToPoints()) - GetLastRowFrameClosing(tb, rowIndex) : 0D;
                // A complete row that cannot also close the table leaves its last line for the next frame.
                if (finalClosing > 0D &&
                    MeasureTableRowSegmentHeight(rowIndex, startLine, take, suppressCellObjects: false) + finalClosing > available + .001D)
                    take = GetPreparedTableRowSegmentLineCountThatFits(tb, style, preparedRows, cols, colPixel, colGapPx,
                        rowIndex, startLine, available, MaximumContinuationHeight(),
                        (canMoveToNextFrame ?? tableFrameHasBodyContent) ||
                            MaximumContinuationHeight() > maxContentHeight + .001D, requireDefaultFirstFragment,
                        maximumLineCount: rowLineCounts[rowIndex] - startLine - 1, spanFlow: spanFlow);
                while (take > 0) {
                    double height = MeasureTableRowSegmentHeight(rowIndex, startLine, take, suppressCellObjects: false);
                    double closing = rowIndex == tb.Rows.Count - 1 && startLine + take == rowLineCounts[rowIndex]
                        ? GetClosingTextPadding(style.SpacingAfter.ToPoints()) : 0D;
                    if (TryReserveTableFragment(rowIndex, startLine, take, height, commit: false, closing)) break;
                    take = GetPreparedTableRowSegmentLineCountThatFits(tb, style, preparedRows, cols, colPixel, colGapPx,
                        rowIndex, startLine, available, MaximumContinuationHeight(),
                        (canMoveToNextFrame ?? tableFrameHasBodyContent) ||
                            MaximumContinuationHeight() > maxContentHeight + .001D, requireDefaultFirstFragment,
                        maximumLineCount: take - 1, spanFlow: spanFlow);
                }
                return take;
            }

            double GetRowFragmentRoom(int rowIndex) => y - TableBottom() - GetLastRowFrameClosing(tb, rowIndex);

            // Only repeated header rows stay whole; a header row styled but not repeated breaks like a body row, as in Word.
            bool CanSplitTableRowIntoRemainingSpace(int rowIndex) =>
                rowIndex >= repeatHeaderRowCount &&
                !TableRowHasViewport(tb, rowIndex, cols) &&
                GetTableRowAllowBreakAcrossPages(style, rowIndex) &&
                rowLineCounts[rowIndex] > 1 &&
                (GetTableRowSegmentLineCountThatFits(rowIndex, 0, GetRowFragmentRoom(rowIndex), requireDefaultFirstFragment: true) > 0 ||
                // No line suits all cells, but each cell can still have a break of its own.
                PreviewOwnCellBreaks(rowIndex, GetRowFragmentRoom(rowIndex)) is { } rows &&
                GetPreparedTableRowSegmentLineCountThatFits(tb, style, rows, cols, colPixel, colGapPx, rowIndex, 0, GetRowFragmentRoom(rowIndex),
                    MaximumContinuationHeight(), canMoveToNextFrame: true, requireDefaultFirstFragment: true, spanFlow: spanFlow) > 0);

            // Rows kept with the row after them move together when the page has no room for them and the start of that row.
            bool MovesKeptRows(int rowIndex) {
                if (!IsTableRowKeptWithNext(style, rowIndex) || IsTableRowKeptWithNext(style, rowIndex - 1)) return false;
                double kept = 0D;
                int next = rowIndex;
                // A row that starts a new page ends the group: keeping the rows before it with that one is impossible.
                for (; next < tb.Rows.Count - 1 && IsTableRowKeptWithNext(style, next) && !GetTableRowPageBreakBefore(style, next + 1); next++)
                    kept += rowHeights[next] + GetTableRowGapAfter(next, tb.Rows.Count, rowGapPx);
                double room = y - TableBottom() - kept;
                double height = rowHeights[next] + (next == tb.Rows.Count - 1 ? GetClosingTextPadding(style.SpacingAfter.ToPoints()) : 0D);
                bool startFits = height <= room + .001D || room > 0D && GetTableRowAllowBreakAcrossPages(style, next) &&
                    rowLineCounts[next] > 1 && !TableRowHasViewport(tb, next, cols) &&
                    GetTableRowSegmentLineCountThatFits(next, 0, room - GetLastRowFrameClosing(tb, next), requireDefaultFirstFragment: true, canMoveToNextFrame: true) > 0;
                return !startFits && kept + height + (hasRepeatableHeader && rowIndex >= headerRowCount ? repeatHeaderHeight : 0D) <= maxContentHeight + .001D;
            }

            bool ShouldBreakBeforeFinalBodyRows(int rowIndex) {
                if (viewportRowGroups[rowIndex] >= rowIndex && !StartsTableViewportRowGroup(viewportRowGroups, rowIndex)) return false;
                int minimumBodyRows = Math.Min(style.MinimumBodyRowsOnLastPage, Math.Max(0, footerStartRowIndex - headerRowCount));
                if (minimumBodyRows <= 0 || footerStartRowIndex - rowIndex != minimumBodyRows || SplitsFinalRows(rowIndex)) {
                    return false;
                }

                double currentRowHeight = rowHeights[rowIndex] + GetTableRowGapAfter(rowIndex, tb.Rows.Count, rowGapPx);
                double finalGroupHeight = remainingRowHeights[rowIndex] + keepFinalRowsWithNextHeight;
                return ShouldBreakBeforeFinalTableBodyRows(
                    rowIndex,
                    headerRowCount,
                    footerStartRowIndex,
                    minimumBodyRows,
                    currentRowHeight,
                    finalGroupHeight,
                    y - TableBottom(),
                    hasRepeatableHeader ? repeatHeaderHeight : 0D,
                    maxContentHeight,
                    IsBelowFrameTop(y));
            }

            void DrawTableRowSegment(int rowIndex, bool renderAsHeader, int startLine, int lineCount, bool suppressCellObjects = false, PageStructElement? existingRowStructureElement = null, double? continuedSpanHeight = null) {
                double rowHeight = continuedSpanHeight ?? MeasureTableRowSegmentHeight(rowIndex, startLine, lineCount, suppressCellObjects);
                double closing = rowIndex == tb.Rows.Count - 1 && startLine + lineCount == rowLineCounts[rowIndex]
                    ? GetClosingTextPadding(style.SpacingAfter.ToPoints()) : 0D;
                if (!suppressCellObjects && (tableHasFootnotes || HasPageFootnotes) &&
                    !TryReserveTableFragment(rowIndex, startLine, lineCount, rowHeight, commit: true, closing)) {
                    if (!style.FitRowsToPage && style.Position == null)
                        throw new ArgumentException("The admitted table row fragment and its footnotes cannot fit within the page content frame.");
                    LeaveFragmentFootnotes();
                }
                void LeaveFragmentFootnotes() => LeaveFootnotesToNextPage(GetTableRowFootnoteSegments(tb, style, preparedRows, cols, colPixel, colGapPx,
                    rowGapPx, spanFlow, rowIndex, startLine, lineCount, y, rowHeight, xOrigin, Math.Max(0D, MaximumContinuationHeight() - repeatHeaderHeight), closing));
                // The fragment was admitted at the height of its text, so its notes take their room before the minimum height does.
                if (startLine > 0 && style.ContinuedRowsKeepMinimumHeight) {
                    bool notes = tableHasFootnotes || HasPageFootnotes;
                    double minimum = Math.Min(GetTableRowMinHeight(style, rowIndex), y - TableBottom() - (notes ? closing : 0D));
                    // More height can let in lines of a merged cell, whose notes need room as well.
                    if (minimum > rowHeight && (!notes || TryReserveTableFragment(rowIndex, startLine, lineCount, minimum, commit: true, closing)))
                        rowHeight = minimum;
                }
                if (!suppressCellObjects && continuedSpanHeight == null && startLine == 0 && lineCount == rowLineCounts[rowIndex] &&
                    style.RowOverflowHeights is { } overflow && rowIndex < overflow.Count && overflow[rowIndex] > rowHeight) {
                    rowHeight = overflow[rowIndex]!.Value;
                    if (tableHasFootnotes) LeaveFragmentFootnotes();
                }
                if (!suppressCellObjects) tableFrameHasBodyContent = true;
                if (style.Position == null) RecordFlowPlacement(y);
                else ResolveFloatingBookmarks(y);
                var geometry = new PreparedTableGeometry(tb, style, preparedRows, colPixel, tableWidth, tableCornerRadius);
                var slice = new TableRowSlice(rowIndex, startLine, lineCount, rowHeight, renderAsHeader, suppressCellObjects);
                PaintPreparedTableRow(geometry, spanFlow, slice, xOrigin, y, EnsureTableStructureElement(),
                    ref pairedBorders, existingRowStructureElement, bodyRowOffset, logicalTopBoundary, logicalBottomBoundary,
                    collapsedBorders: collapsedBorders);
                if (!suppressCellObjects) pageSummary?.MarkDrawn(rowIndex);
                bool wholeRowSegment = startLine == 0 && lineCount == rowLineCounts[rowIndex];
                if (style.Position is { } floatingPosition) ReserveFloatingTable(floatingPosition, xOrigin, y, tableWidth, rowHeight + (wholeRowSegment ? GetTableRowGapAfter(rowIndex, tb.Rows.Count, rowGapPx) : 0), tb, style, flowYBeforeTable);
                if (wholeRowSegment || startLine + lineCount == rowLineCounts[rowIndex])
                    FlushTableSpanFragments(tb, style, spanFlow, preparedRows, colPixel, colGapPx, rowGapPx, xOrigin, EnsureTableStructureElement(), ref pairedBorders, rowIndex,
                        tableCornerRadius, Math.Max(0D, MaximumContinuationHeight() - repeatHeaderHeight), logicalTopBoundary, logicalBottomBoundary,
                        GetClosingTextPadding(style.SpacingAfter.ToPoints()), collapsedBorders: collapsedBorders);
                RecordTableFrameContentBottom(tb, y - rowHeight);
                y -= rowHeight;
                if (wholeRowSegment && GetTableSpanRemainingLineCount(spanFlow, preparedRows, rowIndex) == 0)
                    y -= GetTableRowGapAfter(rowIndex, tb.Rows.Count, rowGapPx);
            }

            void DrawTableRow(int rowIndex, bool renderAsHeader, bool suppressCellObjects = false) =>
                DrawTableRowSegment(rowIndex, renderAsHeader, 0, rowLineCounts[rowIndex], suppressCellObjects);

            bool TryDrawFootnoteLimitedSpanRow(int rowIndex) {
                if ((!tableHasFootnotes && !HasPageFootnotes) || !spanFlow.CoversRow(rowIndex) ||
                    GetTableRowFixedHeight(style, rowIndex).HasValue) return false;
                double maximum = Math.Min(rowHeights[rowIndex], y - TableBottom());
                double minimum = preparedRows.IntrinsicHeights[rowIndex];
                if (maximum < minimum - .001D) return false;
                if (!ProspectiveFragmentNeedsFootnotes(rowIndex, 0, rowLineCounts[rowIndex], maximum)) return false;
                foreach (double height in GetTableSpanFragmentHeightCandidates(spanFlow, style, preparedRows,
                    colPixel, colGapPx, rowGapPx, rowIndex, maximum, minimum)) {
                    double closing = rowIndex == tb.Rows.Count - 1 ? GetClosingTextPadding(style.SpacingAfter.ToPoints()) : 0D;
                    if (!TryReserveTableFragment(rowIndex, 0, rowLineCounts[rowIndex], height, commit: false, closing)) continue;
                    DrawTableRowSegment(rowIndex, rowIndex < headerRowCount, 0, rowLineCounts[rowIndex], continuedSpanHeight: height);
                    if (ContinueCompletedRowSpans(rowIndex)) y -= GetTableRowGapAfter(rowIndex, tb.Rows.Count, rowGapPx);
                    return true;
                }
                return false;
            }

            void DrawSplitTableRow(int rowIndex, bool renderAsHeader) {
                int startLine = 0;
                int totalLines = rowLineCounts[rowIndex];
                PageStructElement? rowStructureElement = null;
                while (startLine < totalLines) {
                    MovePastShortTableFrames(() => MeasureTableRowSegmentHeight(rowIndex, startLine, 1, suppressCellObjects: false),
                        preserve => NewTablePage(rowIndex, startLine, preserveEmptyPage: preserve, admitRunningFrame: false));
                    totalLines = rowLineCounts[rowIndex];
                    double available = GetRowFragmentRoom(rowIndex);
                    double minimumRowSegmentHeight = MeasureTableRowSegmentHeight(rowIndex, startLine, 1, suppressCellObjects: false);
                    // Word lays a line that no page has room for over the end of its own page.
                    bool overflows = minimumRowSegmentHeight > maxContentHeight + 0.001D;
                    if (overflows && !style.FitRowsToPage)
                        throw new ArgumentException("Table row content cannot fit within the available page content height.");
                    if (overflows ? (style.Position == null ? IsBelowFrameTop(y) : rowIndex > 0 || startLine > 0) : available < minimumRowSegmentHeight - 0.001) {
                        NewTablePage(rowIndex, startLine);
                        totalLines = rowLineCounts[rowIndex];
                        available = GetRowFragmentRoom(rowIndex);
                    }
                    // Such a line does not share its page with notes from the page before.
                    while (overflows && style.Position == null && HasPageFootnotes) {
                        NewTablePage(rowIndex, startLine);
                        totalLines = rowLineCounts[rowIndex];
                        available = GetRowFragmentRoom(rowIndex);
                    }
                    if (overflows) available = Math.Max(available, MeasureTableRowSegmentHeight(rowIndex, startLine, 1, suppressCellObjects: false));

                    if (TryAlignTableRowCellBreaks(tb, style, preparedRows, spanFlow, cols, colPixel, colGapPx, rowIndex, startLine, available,
                        MaximumContinuationHeight(), activeColumnFlow?.Options.BalanceTableRowLines == true))
                        totalLines = rowLineCounts[rowIndex];
                    int take = Math.Min(totalLines - startLine, GetTableRowSegmentLineCountThatFits(rowIndex, startLine, available));
                    if (overflows) take = Math.Max(take, 1);
                    while (take == 0) {
                        if (style.FitRowsToPage && !HasPageFootnotes && !tableFrameHasBodyContent) {
                            take = 1;
                            overlaysPageEnd = true;
                            break;
                        }
                        NewTablePage(rowIndex, startLine);
                        totalLines = rowLineCounts[rowIndex];
                        take = GetTableRowSegmentLineCountThatFits(rowIndex, startLine, GetRowFragmentRoom(rowIndex), canMoveToNextFrame: false);
                        if (take == 0 && !HasPageFootnotes && MaximumContinuationHeight() <= maxContentHeight + 0.001D) {
                            if (!style.FitRowsToPage)
                                throw new ArgumentException("The table row reference and the first legal footnote fragment cannot fit within a fresh page content frame.");
                            take = 1;
                            overlaysPageEnd = true;
                        }
                    }
                    DrawTableRowSegment(rowIndex, renderAsHeader && startLine == 0, startLine, take, existingRowStructureElement: rowStructureElement);
                    overlaysPageEnd = false;
                    // The parts of a row share its tagged row. Beside a merged cell, each part is a row of the table of its page, where the
                    // merged cell has a part of its own.
                    if (rowStructureElement == null && !spanFlow.CoversRow(rowIndex) && emitGeneratedStructure && currentPage != null) {
                        rowStructureElement = currentPage.StructElements.LastOrDefault(element => element.StructureType == "TR");
                    }
                    startLine += take;

                    if (startLine < totalLines) {
                        NewTablePage(rowIndex, startLine);
                        totalLines = rowLineCounts[rowIndex];
                    }
                }
            }

            // The last row of a merged cell in a Word table ends with the page when its own text fits, and the merged text
            // goes on over the next page.
            bool TryDrawShortenedSpanRow(int rowIndex) {
                if (!style.GrowLastSpannedRow || tableHasFootnotes || HasPageFootnotes || rowIndex < headerRowCount || !spanFlow.CoversRow(rowIndex) ||
                    GetTableRowFixedHeight(style, rowIndex).HasValue || !GetTableRowAllowBreakAcrossPages(style, rowIndex)) return false;
                double height = y - TableBottom();
                if (height >= rowHeights[rowIndex] || height < preparedRows.IntrinsicHeights[rowIndex] - .001D) return false;
                TableSpanCellFlow[] ending = spanFlow.Cells.Where(span => span.EndRow == rowIndex + 1 && span.ConsumedLines < GetTableSpanLineCount(span, preparedRows)).ToArray();
                int[] CountLines(double candidate) => Array.ConvertAll(ending, span => GetTableSpanAdmittedLineCount(span, style, preparedRows,
                    Math.Max(0D, MaximumContinuationHeight() - repeatHeaderHeight), 0D, span.Height + candidate, span.ProcessedHeight,
                    ResolveTableSpanAlignmentLeadingHeight(span, style, preparedRows, colPixel, colGapPx, rowGapPx, span.Height + candidate)));
                int[] lines = CountLines(height);
                if (lines.Contains(0)) return false;
                // The row ends below the last line that fits.
                foreach (double candidate in GetTableSpanFragmentHeightCandidates(spanFlow, style, preparedRows, colPixel, colGapPx, rowGapPx,
                    rowIndex, height, preparedRows.IntrinsicHeights[rowIndex])) {
                    if (!CountLines(candidate).SequenceEqual(lines)) break;
                    height = candidate;
                }
                DrawTableRowSegment(rowIndex, false, 0, rowLineCounts[rowIndex], continuedSpanHeight: height);
                if (ContinueCompletedRowSpans(rowIndex)) y -= GetTableRowGapAfter(rowIndex, tb.Rows.Count, rowGapPx);
                return true;
            }

            bool ContinueCompletedRowSpans(int rowIndex) {
                if (GetTableRowFixedHeight(style, rowIndex).HasValue) return false;
                int remaining = GetTableSpanRemainingLineCount(spanFlow, preparedRows, rowIndex);
                bool continued = remaining > 0;
                while (remaining > 0) {
                    NewTablePage(rowIndex, rowLineCounts[rowIndex], continuingSpanTail: true);
                    // Reflow can increase the remaining wrapped-line count in a narrower column.
                    // Compare progress within the new frame's layout.
                    remaining = GetTableSpanRemainingLineCount(spanFlow, preparedRows, rowIndex);
                    if (remaining == 0) break;
                    double ContentLeft() => spanFlow.ActiveCells.Where(span => span.EndRow == rowIndex + 1).Sum(span => span.Content?.RemainingHeight ?? 0D);
                    double contentLeft = ContentLeft();
                    double available = Math.Max(0D, y - TableBottom());
                    double required = MeasureTableSpanRemainderHeight(spanFlow, style, preparedRows, colPixel, colGapPx, rowIndex);
                    double closing = rowIndex == tb.Rows.Count - 1 ? GetClosingTextPadding(style.SpacingAfter.ToPoints()) : 0D;
                    if (required <= available + .001D) available = Math.Max(0D, available - closing);
                    double height = Math.Min(required, available);
                    bool HasSpanProgress(double candidate) => spanFlow.ActiveCells.Any(span => span.EndRow == rowIndex + 1 &&
                        (span.Content != null || GetTableSpanAdmittedLineCount(span, style, preparedRows,
                            Math.Max(0D, MaximumContinuationHeight() - repeatHeaderHeight),
                            span.EndRow == tb.Rows.Count ? closing : 0D, candidate, span.ProcessedHeight,
                            ResolveTableSpanAlignmentLeadingHeight(span, style, preparedRows, colPixel, colGapPx, rowGapPx)) > 0));
                    // The least height with a line in it. Word lays a line that no page has room for over the end of its own page.
                    double OverflowingSpanHeight() => GetTableSpanFragmentHeightCandidates(spanFlow, style, preparedRows, colPixel, colGapPx, rowGapPx,
                        rowIndex, required + maxContentHeight, 0D).Where(HasSpanProgress).DefaultIfEmpty(required).Min();
                    if (style.FitRowsToPage && !HasPageFootnotes && !HasSpanProgress(height)) height = OverflowingSpanHeight();
                    else if (tableHasFootnotes || HasPageFootnotes) {
                        bool foundHeight = false;
                        foreach (double candidate in GetTableSpanFragmentHeightCandidates(spanFlow, style, preparedRows,
                            colPixel, colGapPx, rowGapPx, rowIndex, height, 0D)) {
                            if (!HasSpanProgress(candidate)) continue;
                            if (!TryReserveTableFragment(rowIndex, rowLineCounts[rowIndex], 0, candidate, commit: false, closing)) continue;
                            height = candidate;
                            foundHeight = true;
                            break;
                        }
                        if (!foundHeight) {
                            if (HasPageFootnotes) continue;
                            if (style.FitRowsToPage) height = OverflowingSpanHeight();
                            else throw new ArgumentException("The merged cell reference and the first legal footnote fragment cannot fit within a fresh page content frame.");
                        }
                    }
                    DrawTableRowSegment(rowIndex, false, rowLineCounts[rowIndex], 0, continuedSpanHeight: height);
                    int next = GetTableSpanRemainingLineCount(spanFlow, preparedRows, rowIndex);
                    if (next >= remaining && ContentLeft() >= contentLeft - .001D)
                        throw new ArgumentException("Merged table cell content cannot fit within the available continuation frame.");
                    remaining = next;
                }
                return continued;
            }

            int firstRowIndex = skipInitialHeaderRows ? headerRowCount : 0;
            for (int rowIndex = firstRowIndex; rowIndex < tb.Rows.Count; rowIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (pageSummary != null && rowIndex >= footerStartRowIndex) {
                    DrawSummaryFinalFooter(rowIndex);
                    break;
                }
                ReserveTableSpanRemainder(spanFlow, style, preparedRows, colPixel, colGapPx, rowIndex, Math.Max(0D, maxContentHeight - (hasRepeatableHeader && rowIndex >= headerRowCount ? repeatHeaderHeight : 0D)));
                UpdateSummaryReserve(rowIndex);
                if (rowIndex > firstRowIndex && tableFrameHasBodyContent && IsBelowFrameTop(y) && !spanFlow.CoversRow(rowIndex))
                    ClearPictures(rowIndex, followsRow: true);
                // A later row that starts a new page moves there, unless only repeated headers are above it on the
                // page. The top of a later column still has the earlier columns above it.
                if ((rowIndex > 0 || !logicalTopBoundary) && !isRunningContent &&
                    (tableFrameHasBodyContent || activeColumnFlow is { ColumnIndex: > 0 }) &&
                    GetTableRowPageBreakBefore(style, rowIndex))
                    NewTablePage(rowIndex, requireWholeRow: true, physical: true);
                if (!isRunningContent && tableFrameHasBodyContent && MovesKeptRows(rowIndex))
                    NewTablePage(rowIndex, requireWholeRow: true);
                if (viewportRowGroups[rowIndex] >= rowIndex)
                    MovePastShortTableFrames(() => GetTableViewportPlacementHeight(viewportRowGroups, rowHeights, rowIndex, rowGapPx),
                        preserve => NewTablePage(rowIndex, requireWholeRow: true, preserveEmptyPage: preserve, admitRunningFrame: false));
                double placementHeight = GetTableViewportPlacementHeight(viewportRowGroups, rowHeights, rowIndex, rowGapPx);
                if (viewportRowGroups[rowIndex] >= rowIndex && placementHeight > maxContentHeight + 0.001D)
                    throw new ArgumentException("A cell viewport's complete visible row span must fit within one page; divide it into explicit fragments before rendering.");
                double requiredRowHeight = GetTableRowFixedHeight(style, rowIndex) ?? GetTableRowMinHeight(style, rowIndex);
                MovePastShortTableFrames(() => requiredRowHeight,
                    preserve => NewTablePage(rowIndex, preserveEmptyPage: preserve, admitRunningFrame: false));
                // In a header or footer that is cut, a row below others is clipped instead.
                if (style.FitRowsToPage && !(cutsRunningStory && tableFrameHasBodyContent) && (requiredRowHeight > maxContentHeight + 0.001D ||
                    !GetTableRowAllowBreakAcrossPages(style, rowIndex) && rowHeights[rowIndex] > maxContentHeight + 0.001D)) {
                    // A later page can have more room, where the frame around the table takes less of it.
                    if (tableFrameHasBodyContent) NewTablePage(rowIndex, requireWholeRow: true);
                    PdfTableStyle fitted = FitSetRowHeightsToPage(tb, style, maxContentHeight);
                    if (!ReferenceEquals(fitted, style)) {
                        style = fitted;
                        ReflowTableForCurrentFrame(paddingChanged: true);
                    }
                    placementHeight = GetTableViewportPlacementHeight(viewportRowGroups, rowHeights, rowIndex, rowGapPx);
                    requiredRowHeight = GetTableRowFixedHeight(style, rowIndex) ?? GetTableRowMinHeight(style, rowIndex);
                }
                if (requiredRowHeight > maxContentHeight + 0.001D)
                    throw new ArgumentException("Table row height requirement exceeds the available page content height.");
                if (!GetTableRowAllowBreakAcrossPages(style, rowIndex))
                    MovePastShortTableFrames(() => rowHeights[rowIndex],
                        preserve => NewTablePage(rowIndex, requireWholeRow: true, preserveEmptyPage: preserve, admitRunningFrame: false));
                if (rowHeights[rowIndex] > maxContentHeight + 0.001) {
                    if (TableRowHasViewport(tb, rowIndex, cols))
                        throw new ArgumentException("A row containing a cell viewport must fit within one page; divide it into explicit fragments before rendering.");
                    if (!GetTableRowAllowBreakAcrossPages(style, rowIndex) && !style.FitRowsToPage) {
                        throw new ArgumentException("Table row height exceeds the available page content height and row splitting is disabled.");
                    }

                    DrawSplitTableRow(rowIndex, renderAsHeader: rowIndex < headerRowCount);
                    ContinueCompletedRowSpans(rowIndex);
                    y -= GetTableRowGapAfter(rowIndex, tb.Rows.Count, rowGapPx);
                    continue;
                }

                double closingPadding = rowIndex == tb.Rows.Count - 1 ? GetClosingTextPadding(style.SpacingAfter.ToPoints()) : 0D;
                if (ShouldBreakBefore(placementHeight + closingPadding) ||
                    !TryReserveTableFragment(rowIndex, 0, rowLineCounts[rowIndex], rowHeights[rowIndex], commit: false, closingPadding)) {
                    if (TryDrawFootnoteLimitedSpanRow(rowIndex) || TryDrawShortenedSpanRow(rowIndex)) continue;
                    if (CanSplitTableRowIntoRemainingSpace(rowIndex)) {
                        DrawSplitTableRow(rowIndex, renderAsHeader: rowIndex < headerRowCount);
                        ContinueCompletedRowSpans(rowIndex);
                        y -= GetTableRowGapAfter(rowIndex, tb.Rows.Count, rowGapPx);
                        continue;
                    }

                    NewTablePage(rowIndex, requireWholeRow: true);
                } else if (ShouldBreakBeforeFinalBodyRows(rowIndex)) {
                    NewTablePage(rowIndex, requireWholeRow: true);
                }

                placementHeight = GetTableViewportPlacementHeight(viewportRowGroups, rowHeights, rowIndex, rowGapPx);
                // After a page break, a row that does not fit above the headers and the page footer reserve splits here.
                if (pageSummary != null && rowHeights[rowIndex] + closingPadding > y - TableBottom() + .001D &&
                    CanSplitTableRowIntoRemainingSpace(rowIndex)) {
                    DrawSplitTableRow(rowIndex, renderAsHeader: false);
                    ContinueCompletedRowSpans(rowIndex);
                    y -= GetTableRowGapAfter(rowIndex, tb.Rows.Count, rowGapPx);
                    continue;
                }
                if (rowHeights[rowIndex] > maxContentHeight + 0.001D) {
                    if (TableRowHasViewport(tb, rowIndex, cols) || !GetTableRowAllowBreakAcrossPages(style, rowIndex) && !style.FitRowsToPage)
                        throw new ArgumentException("Table row content cannot fit in the current column frame and row splitting is disabled.");
                    DrawSplitTableRow(rowIndex, renderAsHeader: rowIndex < headerRowCount);
                    ContinueCompletedRowSpans(rowIndex);
                    y -= GetTableRowGapAfter(rowIndex, tb.Rows.Count, rowGapPx);
                    continue;
                }
                if (viewportRowGroups[rowIndex] >= rowIndex && placementHeight > y - TableBottom() + 0.001D)
                    throw new ArgumentException("A cell viewport's complete visible row span cannot fit in the current page frame.");

                int finalBodyMinimum = Math.Min(style.MinimumBodyRowsOnLastPage, Math.Max(0, footerStartRowIndex - headerRowCount));
                if (finalBodyMinimum > 0 && footerStartRowIndex - rowIndex == finalBodyMinimum && !SplitsFinalRows(rowIndex)) {
                    double GroupHeight() => remainingRowHeights[rowIndex] + GetClosingTextPadding(style.SpacingAfter.ToPoints());
                    bool GroupFits() => TryReserveTableGroup(rowIndex, tb.Rows.Count - rowIndex, y, y - GroupHeight(), commit: false);
                    if (GroupHeight() <= maxContentHeight + .001D && !GroupFits() &&
                        (tableFrameHasBodyContent || HasPageFootnotes))
                        NewTablePage(rowIndex, requireWholeRow: true);
                    while (GroupHeight() <= maxContentHeight + .001D && !GroupFits() && HasPageFootnotes)
                        NewTablePage(rowIndex, requireWholeRow: true);
                    if (GroupHeight() <= y - TableBottom() + .001D && GroupFits())
                        TryReserveTableGroup(rowIndex, tb.Rows.Count - rowIndex, y, y - GroupHeight(), commit: true);
                }

                bool footnoteLimitedRowDrawn = false;
                while (!TryReserveTableFragment(rowIndex, 0, rowLineCounts[rowIndex], rowHeights[rowIndex], commit: false, closingPadding)) {
                    if (TryDrawFootnoteLimitedSpanRow(rowIndex)) { footnoteLimitedRowDrawn = true; break; }
                    if (CanSplitTableRowIntoRemainingSpace(rowIndex)) break;
                    if (!HasPageFootnotes && !tableFrameHasBodyContent) {
                        overlaysPageEnd = style.FitRowsToPage;
                        if (overlaysPageEnd) break;
                        throw new ArgumentException("The table row reference and the first legal footnote fragment cannot fit within a fresh page content frame.");
                    }
                    NewTablePage(rowIndex, requireWholeRow: true);
                }
                if (footnoteLimitedRowDrawn) continue;
                if (!overlaysPageEnd && !TryReserveTableFragment(rowIndex, 0, rowLineCounts[rowIndex], rowHeights[rowIndex], commit: false, closingPadding)) {
                    DrawSplitTableRow(rowIndex, renderAsHeader: rowIndex < headerRowCount);
                    ContinueCompletedRowSpans(rowIndex);
                    y -= GetTableRowGapAfter(rowIndex, tb.Rows.Count, rowGapPx);
                    continue;
                }

                DrawTableRow(rowIndex, renderAsHeader: rowIndex < headerRowCount);
                overlaysPageEnd = false;
                if (ContinueCompletedRowSpans(rowIndex))
                    y -= GetTableRowGapAfter(rowIndex, tb.Rows.Count, rowGapPx);
            }

            summaryReserve = 0D;
            FlushTableSpanFragments(tb, style, spanFlow, preparedRows, colPixel, colGapPx, rowGapPx, xOrigin, EnsureTableStructureElement(), ref pairedBorders,
                cornerRadius: tableCornerRadius, fullFrameHeight: Math.Max(0D, MaximumContinuationHeight() - repeatHeaderHeight), logicalTopBoundary: logicalTopBoundary, logicalBottomBoundary: logicalBottomBoundary,
                closingPadding: GetClosingTextPadding(style.SpacingAfter.ToPoints()), collapsedBorders: collapsedBorders);
            if (deferredPairedBorders == null) FlushPairedBorders();
            else collapsedBorders?.Flush(sb);
            if (style.Position == null) y -= style.SpacingAfter.ToPoints();
            if (restoreVerticalFlow && (!style.ConsumesVerticalFlow || style.Position != null) && ReferenceEquals(currentPage, pageBeforeTable)) {
                y = ResolveFlowAfterFloat(style.Position, flowYBeforeTable);
            }
        }

    }
}
