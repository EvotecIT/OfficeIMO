namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Logical row and independently consumed merged-cell content at a physical frame boundary.</summary>
        private sealed class TableFlowCursor {
            public TableFlowCursor(int row, int line, TableSpanFlow spans, bool spanTail = false,
                IReadOnlyDictionary<int, CellFlowCursor>? cells = null) {
                Row = row; Line = line; Spans = spans; SpanTail = spanTail;
                Cells = cells;
            }
            public int Row { get; }
            public int Line { get; }
            public TableSpanFlow Spans { get; }
            public bool SpanTail { get; }
            public IReadOnlyDictionary<int, CellFlowCursor>? Cells { get; }
            /// <summary>The height of the table on earlier pages, without repeated headers.</summary>
            public double Drawn { get; init; }
        }

        /// <summary>Accepted geometry and span cuts. Painting consumes this plan without repeating admission.</summary>
        private sealed class TableFragmentPlan {
            public TableFragmentPlan(PreparedTableGeometry geometry, TableFlowCursor start, TableFlowCursor next,
                List<TableRowSlice> slices, double before, double after, double height,
                Dictionary<(int Row, int Column), int> finalSpans, double fullHeight) {
                Geometry = geometry; Start = start; Next = next; Slices = slices; Before = before;
                After = after; Height = height; FinalSpans = finalSpans; FullHeight = fullHeight;
            }
            public PreparedTableGeometry Geometry { get; }
            public TableFlowCursor Start { get; }
            public TableFlowCursor Next { get; }
            public List<TableRowSlice> Slices { get; }
            public double Before { get; }
            public double After { get; }
            public double Height { get; }
            public Dictionary<(int Row, int Column), int> FinalSpans { get; }
            // The tallest frame for body rows below the repeated headers, and for the repeated headers themselves.
            public double FullHeight { get; }
            public double HeaderFullHeight { get; init; }
            public bool Continues => Next.Row < Geometry.Table.Rows.Count;
        }

        /// <summary>
        /// Fits physical rows using the body table's row, paragraph and flexible-span primitives. Preview is inert.
        /// With <paramref name="honorsRowPageBreaks"/>, a row that starts a new page ends the fragment before it.
        /// </summary>
        private TableFragmentPlan? PlanTableFragment(PreparedTableGeometry prepared, TableFlowCursor? position,
            double available, double fullHeight, bool minimumOnly = false, double finalOutset = 0D, bool honorsRowPageBreaks = false) {
            TableBlock table = prepared.Table;
            PdfTableStyle style = position == null ? prepared.Style
                : PrepareTableBorderContinuation(table, prepared.Style, position.Row, position.Line);
            int columns = prepared.Columns, footerStart = table.Rows.Count - style.FooterRowCount;
            var start = position ?? new TableFlowCursor(0, 0, CreateTableSpanFlow(prepared));
            TableSpanFlow spans = start.Spans.CloneCursor();
            bool opensRow = style.BreakRow is { } opening && !spans.CoversRow(opening) && GetTableCellLayouts(table, opening, columns).All(cell => cell.RowSpan <= 1);
            PreparedFlowTableRows rows = ReferenceEquals(style, prepared.Style) || opensRow ? prepared.Rows.WithIndependentHeights()
                : PrepareFlowTableRows(table, style, columns, prepared.Widths, prepared.Gap, prepared.Gap,
                    style.HeaderRowCount, footerStart, prepared.Rows, start.Row, start.Line, spanFlow: spans);
            // Ordered cells retain the original width-bound contained layouts. Border
            // continuation changes neither their source cursors nor paragraph measures.
            foreach (int cellRow in prepared.CellFlows.Keys) {
                rows.Heights[cellRow] = prepared.Rows.Heights[cellRow];
                rows.IntrinsicHeights[cellRow] = prepared.Rows.IntrinsicHeights[cellRow];
            }
            if (style.BreakRow is { } opened && prepared.CellFlows.ContainsKey(opened)) {
                double shift = GetTableRowFixedHeight(style, opened).HasValue ? style.BreakBorders!.FixedHeightShifts[opened] : style.BreakBorders!.MinimumHeightShifts[opened];
                rows.Heights[opened] += shift;
                rows.IntrinsicHeights[opened] += shift;
            } else if (opensRow) {
                rows.Heights[start.Row] = rows.IntrinsicHeights[start.Row] = MeasurePreparedTableRowSegmentHeight(table, style, rows, columns, prepared.Widths,
                    prepared.Gap, start.Row, 0, rows.LineCounts[start.Row], suppressCellObjects: false, refreshHeight: true);
            }
            var geometry = new PreparedTableGeometry(table, style, rows, prepared.Widths, prepared.Width, prepared.CornerRadius, prepared.CellFlows, prepared.SpanFlows);
            var slices = new List<TableRowSlice>();
            int row = start.Row, line = start.Line;
            bool tail = start.SpanTail, initial = position == null;
            IReadOnlyDictionary<int, CellFlowCursor>? cellsPosition = start.Cells;
            double before = initial ? style.SpacingBefore.ToPoints() : 0D, used = before;
            double gap = prepared.Gap;
            // A row that starts a new page ends the fragment, so no whole-row group reaches past it and the table
            // cannot stay whole.
            int GroupRows(int from, int count) => honorsRowPageBreaks ? GetTableRowsBeforePageBreak(style, from, count) : count;
            bool keepWhole = style.KeepTogether && style.SpacingBefore.ToPoints() +
                GetTableRowsHeight(prepared.Rows.Heights, 0, table.Rows.Count, gap) + style.SpacingAfter.ToPoints() <= fullHeight + .001D &&
                GroupRows(0, table.Rows.Count) == table.Rows.Count;
            if (keepWhole) minimumOnly = false;
            // Header rows and the whole body rows that a table starts with. Word 2010 and earlier keep none of them together.
            int startingRows = style.KeepsRepeatedHeaderWithWholeRowsOnly ||
                GetTableRepeatHeaderRowCount(style) == 0 && style.MinimumBodyRowsOnFirstPage == 0 ? 0
                : Math.Min(table.Rows.Count, style.HeaderRowCount + style.MinimumBodyRowsOnFirstPage);
            int requiredFirstRows = style.KeepsRepeatedHeaderWithWholeRowsOnly ? 0 : style.HeaderRowCount + Math.Min(GetTableFirstPageBodyRowPreference(style, table.Rows.Count),
                Math.Max(0, footerStart - style.HeaderRowCount));
            bool StartsWithRequiredRows() => !initial || row >= Math.Max(1, requiredFirstRows);
            int repeated = !initial && row >= style.HeaderRowCount ? GetTableRepeatHeaderRowCount(style) : 0;
            double repeatedHeight = 0D;
            for (int header = 0; header < repeated; header++)
                repeatedHeight += rows.Heights[header] + GetTableRowGapAfter(header, table.Rows.Count, gap);
            // As in tables of plain text, the headers stay out where the row could not go on below them under its paragraph rules.
            // A row of an exact height can be shorter than its first line and still fit whole.
            if (repeated > 0 && !tail && !geometry.CellFlows.ContainsKey(row) && rows.LineCounts[row] - line > 1 &&
                (line > 0 || rows.Heights[row] > available - repeatedHeight + .001D) && GetTableRowAllowBreakAcrossPages(style, row) &&
                GetPreparedTableRowSegmentLineCountThatFits(table, style, rows, columns, prepared.Widths, gap, row, line, available - repeatedHeight,
                    fullHeight, canMoveToNextFrame: true, spanFlow: spans) == 0) {
                repeated = 0;
                repeatedHeight = 0D;
            }
            double textFrameHeight = Math.Max(0D, fullHeight - repeatedHeight);
            // The first body row shares the frame with the header rows that stay with it.
            double FrameHeightBelowHeader() => initial && row == style.HeaderRowCount && KeepsRepeatedHeaderWithFirstBodyFragment(style, table.Rows.Count)
                ? Math.Max(0D, fullHeight - GetTableRowsHeight(rows.Heights, 0, row, gap)) : textFrameHeight;
            if (!initial && style.PageContinuationSpacingBefore.ToPoints() > 0D) {
                double required = !tail && geometry.CellFlows.ContainsKey(row)
                    ? PlanContainedCellRow(geometry, row, cellsPosition, double.PositiveInfinity, textFrameHeight, true, out _)?.Height ?? 0D
                    : tail ? MeasureTableSpanRemainderHeight(spans, style, rows, prepared.Widths, gap, row,
                    minimumFragmentFrameHeight: textFrameHeight) : MeasurePreparedTableRowSegmentHeight(table, style, rows,
                    columns, prepared.Widths, gap, row, line, 1, false);
                before = Math.Min(style.PageContinuationSpacingBefore.ToPoints(), Math.Max(0D, available - repeatedHeight - required));
                used = before;
            }
            // A repeated header shows its merged cells whole again, whatever the body's merged cells have consumed.
            TableSpanFlow? headerSpans = repeated > 0 ? CreateTableSpanFlow(geometry) : null;
            for (int header = 0; header < repeated; header++) {
                double headerGap = GetTableRowGapAfter(header, table.Rows.Count, gap);
                TableRowSlice headerSlice;
                if (geometry.CellFlows.ContainsKey(header)) {
                    headerSlice = PlanContainedCellRow(geometry, header, null, rows.Heights[header], fullHeight,
                        false, out _, rows.Heights[header], repeatedHeader: true) ?? throw new ArgumentException("A repeating nested-table header exceeds its measured frame.");
                } else headerSlice = new TableRowSlice(header, 0, rows.LineCounts[header], rows.Heights[header], true, true);
                headerSlice.GapAfter = headerGap;
                headerSpans!.AdmitRow(header, -used, -used - rows.Heights[header], gap);
                headerSlice.CompletedSpans = AdvancePlannedTableSpans(headerSpans, style, rows, prepared.Widths, gap, fullHeight, GetCompletedHeaderRow(headerSpans, header, repeated));
                slices.Add(headerSlice);
                used += rows.Heights[header] + headerGap;
            }
            int contentStart = slices.Count;
            // A row that fits stays when only the space below it does not.
            double GapAfter(int completed) => Math.Min(GetTableRowGapAfter(completed, table.Rows.Count, gap), Math.Max(0D, available - used));
            while (row < table.Rows.Count) {
                cancellationToken.ThrowIfCancellationRequested();
                if (slices.Count >= MaximumTextLayoutLines) throw new InvalidDataException("Table flow exceeded the 100,000-fragment limit.");
                double room = available - used;
                if (room <= .001D) break;
                // A row that starts a new page ends the fragment, unless only repeated headers are above it.
                if (honorsRowPageBreaks && line == 0 && !tail && cellsPosition == null && slices.Count > contentStart &&
                    GetTableRowPageBreakBefore(style, row)) break;
                if (!tail && geometry.CellFlows.ContainsKey(row)) {
                    ReserveTableSpanRemainder(spans, style, rows, prepared.Widths, gap, row, textFrameHeight);
                    int firstRows = initial && row == 0 ? GroupRows(0, startingRows) : 0;
                    double firstHeight = GetTableRowsHeight(rows.Heights, row, firstRows, gap);
                    if (firstRows > 0 && firstHeight <= textFrameHeight + .001D && firstHeight > room + .001D) break;
                    int lastRows = Math.Min(style.MinimumBodyRowsOnLastPage, Math.Max(0, footerStart - style.HeaderRowCount));
                    if (cellsPosition == null && lastRows > 0 && footerStart - row == lastRows && GroupRows(row, table.Rows.Count - row) == table.Rows.Count - row) {
                        double lastHeight = GetTableRowsHeight(rows.Heights, row, table.Rows.Count - row, gap) + style.SpacingAfter.ToPoints();
                        if (lastHeight <= textFrameHeight + .001D && lastHeight > room + .001D) break;
                    }
                    if (row == table.Rows.Count - 1) room = Math.Max(0D, room - style.SpacingAfter.ToPoints() - finalOutset);
                    TableRowSlice? contained = PlanContainedCellRow(geometry, row, cellsPosition, room, FrameHeightBelowHeader(),
                        minimumOnly, out var nextCells, cellsPosition == null ? rows.Heights[row]
                            : MeasureTableSpanRemainderHeight(spans, style, rows, prepared.Widths, gap, row, subtractAdmittedHeight: true));
                    if (contained == null) break;
                    spans.AdmitRow(row, -used, -used - contained.Height, gap);
                    slices.Add(contained);
                    used += contained.Height;
                    if (!contained.CompletesCellRow) { cellsPosition = nextCells; line = 1; break; }
                    contained.CompletedSpans = AdvancePlannedTableSpans(spans, style, rows, prepared.Widths, gap, textFrameHeight, row);
                    if (GetTableSpanRemainingLineCount(spans, rows, row) > 0) {
                        line = rows.LineCounts[row]; tail = true; cellsPosition = null;
                        break;
                    }
                    contained.GapAfter = GapAfter(row);
                    used += contained.GapAfter;
                    row++; line = 0; cellsPosition = null;
                    if (minimumOnly && StartsWithRequiredRows()) break;
                    continue;
                }
                ReserveTableSpanRemainder(spans, style, rows, prepared.Widths, gap, row, textFrameHeight);
                int remaining = rows.LineCounts[row] - line;
                double height;
                int take;
                if (tail) {
                    double required = MeasureTableSpanRemainderHeight(spans, style, rows, prepared.Widths, gap, row);
                    if (row == table.Rows.Count - 1 && required + style.SpacingAfter.ToPoints() + finalOutset > room + .001D)
                        room = Math.Max(0D, room - style.SpacingAfter.ToPoints() - finalOutset);
                    height = Math.Min(required, room);
                    bool progress = spans.ActiveCells.Any(span => span.EndRow == row + 1 && (span.Content != null
                        ? FitTableSpanContent(style, span, height, textFrameHeight, completesRows: true) != null : GetTableSpanAdmittedLineCount(span, style, rows, textFrameHeight, 0D, height, span.ProcessedHeight,
                            ResolveTableSpanAlignmentLeadingHeight(span, style, rows, prepared.Widths, gap, gap)) > 0));
                    if (!progress) break;
                    take = 0;
                } else {
                    height = MeasurePreparedTableRowSegmentHeight(table, style, rows, columns, prepared.Widths,
                        gap, row, line, remaining, false);
                    if (row == table.Rows.Count - 1 && height + style.SpacingAfter.ToPoints() + finalOutset > room + .001D)
                        room = Math.Max(0D, room - style.SpacingAfter.ToPoints() - finalOutset);
                    int minimumRows = initial && row == 0
                        ? GroupRows(0, startingRows) : 0;
                    double groupHeight = GetTableRowsHeight(rows.Heights, row, minimumRows, gap);
                    int finalMinimum = Math.Min(style.MinimumBodyRowsOnLastPage, Math.Max(0, footerStart - style.HeaderRowCount));
                    if (line == 0 && finalMinimum > 0 && footerStart - row == finalMinimum && GroupRows(row, table.Rows.Count - row) == table.Rows.Count - row) {
                        double finalHeight = GetTableRowsHeight(rows.Heights, row, table.Rows.Count - row, gap) + style.SpacingAfter.ToPoints();
                        if (finalHeight <= textFrameHeight + .001D && finalHeight > room + .001D) break;
                    }
                    if (minimumRows > 0 && groupHeight <= textFrameHeight + .001D && groupHeight > room + .001D) break;
                    take = remaining;
                    bool flexibleSpan = line == 0 && spans.CoversRow(row) &&
                        !GetTableRowFixedHeight(style, row).HasValue;
                    if (flexibleSpan && rows.IntrinsicHeights[row] <= room + .001D &&
                        (height > room + .001D || minimumOnly)) {
                        height = minimumOnly ? rows.IntrinsicHeights[row] : Math.Min(height, room);
                    }
                    bool canSplit = remaining > 1 && GetTableRowAllowBreakAcrossPages(style, row) &&
                        (row >= GetTableRepeatHeaderRowCount(style) || height > textFrameHeight + .001D);
                    if (height > room + .001D || minimumOnly && canSplit) {
                        if (!canSplit) break;
                        take = GetPreparedTableRowSegmentLineCountThatFits(table, style, rows, columns, prepared.Widths,
                            gap, row, line, room, textFrameHeight, canMoveToNextFrame: room + .001D < textFrameHeight,
                            requireDefaultFirstFragment: line == 0);
                        if (minimumOnly && take > 0) {
                            var cells = GetTableCellLayouts(table, row, columns);
                            for (int count = 1; count < take; count++) {
                                if (!IsTableRowFragmentBoundaryAllowed(rows.Lines[row], cells, line, count,
                                    textFrameHeight, requireDefaultFirstFragment: line == 0)) continue;
                                take = count;
                                break;
                            }
                        }
                        if (take == 0) break;
                        height = MeasurePreparedTableRowSegmentHeight(table, style, rows, columns, prepared.Widths,
                            gap, row, line, take, false);
                    }
                }
                var slice = new TableRowSlice(row, line, take, height, row < style.HeaderRowCount && line == 0 && !tail);
                spans.AdmitRow(row, -used, -used - height, gap);
                used += height;
                slices.Add(slice);
                bool rowComplete = tail || line + take == rows.LineCounts[row];
                if (rowComplete) slice.CompletedSpans = AdvancePlannedTableSpans(spans, style, rows, prepared.Widths,
                    gap, textFrameHeight, row);
                bool hasTail = rowComplete && GetTableSpanRemainingLineCount(spans, rows, row) > 0;
                if (hasTail) { line = rows.LineCounts[row]; tail = true; break; }
                if (rowComplete) {
                    slice.GapAfter = GapAfter(row);
                    used += slice.GapAfter;
                    row++; line = 0; tail = false;
                } else { line += take; break; }
                if (minimumOnly && StartsWithRequiredRows()) break;
            }
            if (slices.Count == contentStart) return null;
            // Repeated header rows go to the next frame when this one has no room for the start of the row below them.
            bool HasBody(List<TableRowSlice> placed) => placed.Any(slice => slice.Row >= style.HeaderRowCount);
            if (initial && available < fullHeight - .001D && KeepsRepeatedHeaderWithFirstBodyFragment(style, table.Rows.Count) && !HasBody(slices) &&
                PlanTableFragment(prepared, null, fullHeight, fullHeight, finalOutset: finalOutset, honorsRowPageBreaks: honorsRowPageBreaks) is { } whole &&
                HasBody(whole.Slices)) return null;
            var finalSpans = AdvancePlannedTableSpans(spans, style, rows, prepared.Widths, gap, textFrameHeight, -1);
            if (row < table.Rows.Count && tail && GetTableSpanRemainingLineCount(spans, rows, row) == 0) {
                row++; line = 0; tail = false;
            }
            double after = row == table.Rows.Count ? style.SpacingAfter.ToPoints() : 0D;
            if (used + after + (row == table.Rows.Count ? finalOutset : 0D) > available + .001D) return null;
            if (keepWhole && row < table.Rows.Count) return null;
            return new TableFragmentPlan(geometry, start, new TableFlowCursor(row, line, spans, tail, cellsPosition) {
                    Drawn = start.Drawn + slices.Where(slice => !slice.IsRepeatedHeader).Sum(slice => slice.Height + slice.GapAfter)
                }, slices,
                before, after, used + after, finalSpans, textFrameHeight) { HeaderFullHeight = fullHeight };
        }

        // The last repeated header row also ends merged cells that reach into header rows that are not repeated.
        private static int GetCompletedHeaderRow(TableSpanFlow spans, int row, int repeated) =>
            row == repeated - 1 && spans.ActiveCells.Any(span => span.EndRow > repeated) ? -1 : row;

        private Dictionary<(int Row, int Column), int> AdvancePlannedTableSpans(TableSpanFlow spans,
            PdfTableStyle style, PreparedFlowTableRows rows, double[] widths, double gap, double fullHeight, int completedRow) {
            var cuts = new Dictionary<(int Row, int Column), int>();
            foreach (TableSpanCellFlow span in spans.ActiveCells) {
                if (span.Height <= .001D || completedRow >= 0 && span.EndRow != completedRow + 1) continue;
                span.AlignmentLeadingHeight ??= ResolveTableSpanAlignmentLeadingHeight(span, style, rows, widths, gap, gap, span.Height);
                int count = span.Content == null ? GetTableSpanAdmittedLineCount(span, style, rows, fullHeight, 0D, completesRows: completedRow >= 0)
                    : AdvanceTableSpanContent(span, FitTableSpanContent(style, span, span.Height, fullHeight, completedRow >= 0)) ? 1 : 0;
                cuts.Add((span.Row, span.Cell.Column), count);
                span.ConsumedLines += count;
                span.DestinationEmitted = true;
                span.ProcessedHeight += span.Height;
                span.Height = 0D;
            }
            return cuts;
        }

        private void PaintTableFragment(TableFragmentPlan plan, double frameX, double frameWidth, ref double top,
            double? originX = null, int? structureParent = null, bool noteContext = true, double? tableLeft = null) {
            PreparedTableGeometry geometry = plan.Geometry;
            TableBlock table = geometry.Table;
            PdfTableStyle style = geometry.Style;
            TableSpanFlow bodySpans = plan.Start.Spans.CloneCursor();
            TableSpanFlow? headerSpans = plan.Slices[0].IsRepeatedHeader ? CreateTableSpanFlow(geometry) : null;
            double left = tableLeft ?? ResolveTableX(table.Alignment, style, (originX ?? currentOpts.MarginLeft.ToPoints()) + frameX, frameWidth, geometry.Width);
            int? parent = structureParent ?? (noteContext ? RegisterStructureContainer("Note") : null);
            int? structure = RegisterStructureContainer("Table", parent, alternativeText: style.AltText);
            StringBuilder? paired = null;
            top -= plan.Before;
            var collapsedBorders = style.CollapseHorizontalCellBorders ? new CollapsedTableBorders(style.BreakBorders) : null;
            using TableLineScope lines = CollectTableLines();
            foreach (TableRowSlice slice in plan.Slices) {
                cancellationToken.ThrowIfCancellationRequested();
                TableSpanFlow spans = slice.IsRepeatedHeader ? headerSpans! : bodySpans;
                int formFields = currentPage!.FormFields.Count;
                PaintPreparedTableRow(geometry, spans, slice, left, top, structure, ref paired, collapsedBorders: collapsedBorders, admitsSpans: true);
                int completedRow = slice.IsRepeatedHeader ? GetCompletedHeaderRow(spans, slice.Row, GetTableRepeatHeaderRowCount(style)) : slice.Row;
                if (slice.CompletedSpans != null)
                    FlushTableSpanFragments(table, style, spans, geometry.Rows, geometry.Widths, geometry.Gap, geometry.Gap,
                        left, structure, ref paired, completedRow, geometry.CornerRadius,
                        slice.IsRepeatedHeader ? plan.HeaderFullHeight : plan.FullHeight,
                        acceptedLineCounts: slice.CompletedSpans, collapsedBorders: collapsedBorders);
                // Repeated header rows keep their pictures, but a check box or form field of a cell exists once.
                if (slice.IsRepeatedHeader)
                    for (int index = currentPage.FormFields.Count - 1; index >= formFields; index--)
                        if (currentPage.FormFields[index].InlineField == null) currentPage.FormFields.RemoveAt(index);
                top -= slice.Height + slice.GapAfter;
            }
            FlushTableSpanFragments(table, style, bodySpans, geometry.Rows, geometry.Widths, geometry.Gap, geometry.Gap,
                left, structure, ref paired, cornerRadius: geometry.CornerRadius, fullFrameHeight: plan.FullHeight,
                acceptedLineCounts: plan.FinalSpans, collapsedBorders: collapsedBorders);
            if (paired != null) sb.Append(paired);
            bool within = plan.Next.Line > 0 || plan.Next.SpanTail || plan.Next.Cells != null;
            collapsedBorders?.Flush(sb, plan.Continues && (within || plan.Next.Row > 0) ? plan.Next.Row - (within ? 0 : 1) : null);
            top -= plan.After;
        }
    }
}
