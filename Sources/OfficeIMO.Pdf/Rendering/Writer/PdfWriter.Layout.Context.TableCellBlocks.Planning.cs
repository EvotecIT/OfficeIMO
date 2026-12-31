namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Fits each cell independently to one shared physical row fragment.</summary>
        private TableRowSlice? PlanContainedCellRow(PreparedTableGeometry geometry, int row,
            IReadOnlyDictionary<int, CellFlowCursor>? positions, double available, double fullHeight,
            bool minimumOnly, out Dictionary<int, CellFlowCursor> next, double reservedHeight = 0D, bool repeatedHeader = false) {
            next = new Dictionary<int, CellFlowCursor>();
            var fragments = new Dictionary<int, NoteFlowFragment?>();
            double height = 0D;
            bool complete = true;
            double? fixedHeight = GetTableRowFixedHeight(geometry.Style, row);
            // A row of exact height cuts what does not fit. Other rows split when they may, or when no page can hold them.
            bool canSplit = !fixedHeight.HasValue && (geometry.Rows.Heights[row] > fullHeight + .001D ||
                row >= GetTableRepeatHeaderRowCount(geometry.Style) && GetTableRowAllowBreakAcrossPages(geometry.Style, row));
            foreach (PreparedCellFlow cell in geometry.CellFlows[row]) {
                CellFlowCursor cursor = positions != null && positions.TryGetValue(cell.Cell.Column, out var value) ? value : default;
                double pad = GetTableCellPaddingTop(geometry.Style, row, cell.Cell.Column) +
                    GetTableCellPaddingBottom(geometry.Style, row, cell.Cell.Column);
                if (positions == null && cell.WholeContentHeight is { } whole) height = Math.Max(height, Math.Min(whole + pad, fullHeight));
                if (cursor.Unit >= cell.Units.Count) {
                    fragments[cell.Cell.Column] = null;
                    next[cell.Cell.Column] = cursor;
                    continue;
                }
                foreach (FootnoteUnit unit in cell.Units) unit.MaximumKeepHeight = Math.Max(0D, fullHeight - pad);
                NoteFlowFragment? fragment = FitNoteFlowUnits(cell.Units, cursor.Unit, cursor.Table,
                    fixedHeight.HasValue ? double.PositiveInfinity : Math.Max(0D, available - pad), clipTrailingSpacing: false,
                    minimumOnly && !fixedHeight.HasValue, relaxOversizedParagraphKeeps: true);
                if (fragment == null) return null;
                bool cellComplete = fragment.NextStart >= cell.Units.Count;
                if (!cellComplete && !canSplit) return null;
                fragments[cell.Cell.Column] = fragment;
                next[cell.Cell.Column] = new CellFlowCursor(fragment.NextStart, fragment.NextTable);
                height = Math.Max(height, fragment.Height + pad);
                complete &= cellComplete;
            }
            if (fixedHeight.HasValue) height = Math.Min(fixedHeight.Value, fullHeight);
            else if (positions == null) height = Math.Max(height, GetTableRowMinHeight(geometry.Style, row));
            // Merged cells that end in this row can need more room than its own cells.
            if (complete && !fixedHeight.HasValue && !minimumOnly) height = Math.Max(height, Math.Min(reservedHeight, available));
            if (height > available + .001D) return null;
            return new TableRowSlice(row, positions == null ? 0 : 1,
                complete ? geometry.Rows.LineCounts[row] : 0, height, row < geometry.Style.HeaderRowCount, repeatedHeader) {
                CellFragments = fragments, CompletesCellRow = complete
            };
        }

        /// <summary>Ordinary body tables use the same accepted nested-table plans as note stories.</summary>
        private void RenderContainedCellTable(TableBlock table, PdfTableStyle style, IList<IPdfBlock> blocks, int index, IPdfBlock? nextBlock) {
            double frameWidth = currentOpts.PageWidth.ToPoints() - currentOpts.MarginLeft.ToPoints() - currentOpts.MarginRight.ToPoints();
            if (style.Position != null) style = WithoutFlowSpacing(style);
            PreparedTableGeometry geometry = PrepareTableGeometry(table, PreparePairedTableBorders(table, style), frameWidth);
            style = geometry.Style;
            // A first row that starts a new page takes the whole table there, unless nothing is above it yet.
            if (!isRunningContent && GetTableRowPageBreakBefore(style, 0) &&
                (y < GetCurrentFramePageStartY() - .001D || activeColumnFlow is { ColumnIndex: > 0 })) NewPage(forcePhysicalPage: true);
            if (style.Position is { } position) {
                RenderFloatingContainedTable(geometry, position, frameWidth, GetPrecedingFlowBlock(blocks, index));
                return;
            }
            if (!isRunningContent && style.KeepWithNext && nextBlock != null && !TableSplitsAtRowPageBreak(style, table.Rows.Count)) {
                double tableHeight = style.SpacingBefore.ToPoints() + GetTableRowsHeight(geometry.Rows.Heights, 0, table.Rows.Count, geometry.Gap) + style.SpacingAfter.ToPoints();
                double next = MeasureKeepWithNextChainHeight(blocks, index + 1, currentOpts.MarginLeft.ToPoints(), frameWidth,
                    currentOpts.DefaultFontSize.ToPoints(), tableHeight);
                double kept = tableHeight + next + GetClosingContainerPadding();
                if (kept <= GetFullPageContentHeight() + .001D && kept > y - FootnoteBodyBottom + .001D)
                    NewPage();
            }
            TableFlowCursor? cursor = null;
            bool movedToFullFrame = false;
            (double flowTop, LayoutResult.Page? flowPage) = (y, currentPage);
            while (cursor == null || cursor.Row < table.Rows.Count) {
                cancellationToken.ThrowIfCancellationRequested();
                double closing = GetClosingContainerPadding();
                double rowTop = y;
                double rowHeight = geometry.Rows.Heights[cursor?.Row ?? 0];
                // The table keeps its place in the frame, so it goes below a header picture even when it would fit beside it.
                ClearTableOfPictures(0D, frameWidth, rowHeight, rowHeight, FootnoteBodyBottom + closing, 0D, _ => 0D);
                TableFragmentPlan? fragment = PlanTableFragment(geometry, cursor, y - FootnoteBodyBottom - closing, GetFullPageContentHeight() - closing,
                    honorsRowPageBreaks: !isRunningContent);
                if (fragment == null && y < rowTop && rowTop >= GetCurrentFramePageStartY() - .001D) {
                    // The next page can hold the same header picture, so a table that needs the room keeps the top of this one.
                    y = rowTop;
                    fragment = PlanTableFragment(geometry, cursor, y - FootnoteBodyBottom - closing, GetFullPageContentHeight() - closing,
                        honorsRowPageBreaks: !isRunningContent);
                }
                if (fragment == null) {
                    bool atFrameTop = y >= GetCurrentFramePageStartY() - .001D;
                    // Balanced columns can be too short for a row that the next page's columns hold.
                    if (!atFrameTop || IsBalancedColumnFrame() && !movedToFullFrame) {
                        movedToFullFrame = atFrameTop;
                        PrepareTableFrameContinuation(table, cursor?.Row ?? 0);
                        NewPage(forcePhysicalPage: atFrameTop);
                        continue;
                    }
                    // No page holds this row, and nothing in it can be split. Like Word, it runs past the bottom of the page.
                    fragment = PlanTableFragment(geometry, cursor, double.PositiveInfinity, GetFullPageContentHeight() - closing,
                        minimumOnly: true, honorsRowPageBreaks: !isRunningContent);
                    if (fragment == null) throw new ArgumentException("The first legal nested-table row fragment exceeds the available page body height.");
                }
                movedToFullFrame = false;
                double top = y;
                RecordFlowPlacement(top - fragment.Before);
                PaintTableFragment(fragment, 0D, frameWidth, ref top, noteContext: false);
                RecordTableFrameContentBottom(table, top + fragment.After + fragment.Slices[fragment.Slices.Count - 1].GapAfter);
                y = top;
                cursor = fragment.Next;
                if (!fragment.Continues) break;
                PrepareTableFrameContinuation(table, cursor.Row);
                NewPage();
            }
            if (!style.ConsumesVerticalFlow && ReferenceEquals(currentPage, flowPage)) y = flowTop;
        }

        /// <summary>
        /// Places a table that floats on the page and holds ordered cell content. Text runs beside or below it as for
        /// other floating tables; rows that do not fit go on at the top of the next page.
        /// </summary>
        private void RenderFloatingContainedTable(PreparedTableGeometry geometry, PdfTablePosition position, double frameWidth, IPdfBlock? precedingBlock) {
            TableBlock table = geometry.Table;
            PdfTableStyle style = geometry.Style;
            double height = GetTableRowsHeight(geometry.Rows.Heights, 0, table.Rows.Count, geometry.Gap);
            if (CoversEarlierParagraphs(position, precedingBlock, PositionTableX(position, geometry.Width, table, style) + style.HorizontalOffset.ToPoints(),
                geometry.Width, height)) NewBlockFrame(forcePhysicalPage: true);
            double flowTop = y;
            LayoutResult.Page? flowPage = currentPage;
            bool staysOnPage = isRunningContent || KeepsFloatOnPage(position), pageBounded = position.VerticalAnchor == PdfTableAnchor.Page;
            double Bottom() => staysOnPage ? -currentOpts.PageHeight.ToPoints() : pageBounded ? 0D : FootnoteBodyBottom;
            double fullHeight = staysOnPage ? 2D * currentOpts.PageHeight.ToPoints() : pageBounded ? currentOpts.PageHeight.ToPoints() : GetFullPageContentHeight();
            // Margins, columns and the inner side of the page can change from one frame to the next.
            double Left() => PositionTableX(position, geometry.Width, table, style) + style.HorizontalOffset.ToPoints();
            double left = 0D;
            void Place() {
                left = Left();
                y = PositionTableY(position, Math.Min(fullHeight, height));
                if (staysOnPage) y = Math.Max(y, Math.Min(height, currentOpts.PageHeight.ToPoints()));
                AvoidFloatingTable(position, left, geometry.Width, height);
            }
            Place();
            TableFlowCursor? cursor = null;
            bool moved = false;
            while (cursor == null || cursor.Row < table.Rows.Count) {
                cancellationToken.ThrowIfCancellationRequested();
                TableFragmentPlan? fragment = PlanTableFragment(geometry, cursor, y - Bottom(), fullHeight, honorsRowPageBreaks: !isRunningContent);
                if (fragment == null && !moved && !staysOnPage) {
                    NewPage();
                    (flowTop, flowPage, moved) = (y, currentPage, true);
                    if (cursor == null) Place();
                    else left = Left();
                    continue;
                }
                fragment ??= PlanTableFragment(geometry, cursor, double.PositiveInfinity, fullHeight, minimumOnly: true,
                    honorsRowPageBreaks: !isRunningContent);
                if (fragment == null) throw new ArgumentException("The first legal nested-table row fragment exceeds the available page body height.");
                double top = y;
                PaintTableFragment(fragment, 0D, frameWidth, ref top, noteContext: false, tableLeft: left);
                ReserveFloatingTable(position, left, y, geometry.Width, y - top, table, style, flowTop);
                cursor = fragment.Next;
                if (!fragment.Continues) break;
                NewPage();
                left = Left();
                moved = false;
            }
            y = ReferenceEquals(currentPage, flowPage) ? ResolveFlowAfterFloat(position, flowTop) : GetCurrentFramePageStartY();
        }
    }
}
