namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private readonly List<(LayoutResult.Page? Page, double Left, double Right, double Top, double Bottom, bool AllowOverlap)> floatingTables = new();

        private sealed class FloatingFlowCapture {
            public List<PdfLayoutRegion> PaintedRegions { get; } = new();
            public HashSet<int> FlowPages { get; } = new();
        }
        private readonly Stack<FloatingFlowCapture> activeFloatingFlowCaptures = new();

        private void RecordFlowPlacement(double topY) {
            foreach (var capture in activeFloatingFlowCaptures) capture.FlowPages.Add(pages.Count + 1);
            ResolveFloatingBookmarks(topY);
        }

        private readonly List<(LayoutResult.Page Page, PageNamedDestination Destination)> pendingFloatingBookmarks = new();

        private void QueueFloatingBookmark(string name) {
            EnsurePage();
            var destination = new PageNamedDestination { Name = name, Y = y, AttachToNextStructure = true };
            currentPage!.NamedDestinations.Add(destination);
            pendingFloatingBookmarks.Add((currentPage, destination));
        }

        private void ResolveFloatingBookmarks(double topY) {
            if (pendingFloatingBookmarks.Count == 0) return;
            Dictionary<LayoutResult.Page, HashSet<PageNamedDestination>>? movedByPage = null;
            foreach (var pending in pendingFloatingBookmarks) {
                pending.Destination.Y = topY;
                if (!ReferenceEquals(pending.Page, currentPage)) {
                    movedByPage ??= new Dictionary<LayoutResult.Page, HashSet<PageNamedDestination>>();
                    if (!movedByPage.TryGetValue(pending.Page, out HashSet<PageNamedDestination>? moved)) {
                        moved = new HashSet<PageNamedDestination>();
                        movedByPage.Add(pending.Page, moved);
                    }
                    moved.Add(pending.Destination);
                    currentPage!.NamedDestinations.Add(pending.Destination);
                }
            }
            if (movedByPage != null) {
                foreach (var moved in movedByPage)
                    moved.Key.NamedDestinations.RemoveAll(moved.Value.Contains);
            }
            pendingFloatingBookmarks.Clear();
        }

        // A page group continued on this page anchors to its own side margins.
        // A header or footer is laid out in its own context; its physical page decides parity.
        private int PhysicalPageNumberForPosition => PicturePage;

        private PdfCreateOptions PageAnchorOptions => measuredKeepPageOptions ?? (activeContainerScopes.Count > 0 ? activeContainerScopes[0].PageOptions
            : continuedPageAnchorOptions ?? currentPage?.Options ?? currentOpts);

        private const double WordBorderlessFloatingTableRightEdge = 0.75D;
        private const double WordMinimumFloatingTableTextDistance = 0.5D;
        private const double WordFloatingTableContact = 0.05D;

        private readonly record struct FloatingTableOutsideEdges(double Placement, double Left, double Right);

        private readonly System.Runtime.CompilerServices.ConditionalWeakTable<TableBlock, Tuple<PdfTableStyle, FloatingTableOutsideEdges>> floatingTableEdges = new();

        /// <summary>
        /// The paint a floating table carries beyond its grid, as Word measures it. The first row's
        /// outer left border places the grid; text clears the widest outer border on each side
        /// across all rows. A cell without its own borders takes the table's uniform grid border,
        /// and a table with no right border anywhere still reaches 0.75pt past its grid.
        /// </summary>
        private FloatingTableOutsideEdges GetFloatingTableOutsideEdges(PdfTablePosition position, TableBlock table, PdfTableStyle style) {
            if (!position.UsesWordOutsideEdges) return default;
            if (floatingTableEdges.TryGetValue(table, out var cached) && ReferenceEquals(cached.Item1, style)) return cached.Item2;
            int columns = GetTableColumnCount(table);
            double placement = 0D, left = 0D, right = 0D;
            bool firstRow = true;
            for (int row = 0; row < table.Rows.Count; row++) {
                List<TableCellLayout> cells = GetTableCellLayouts(table, row, columns);
                if (cells.Count == 0) continue;
                TableCellLayout first = cells[0], last = cells[0];
                foreach (TableCellLayout cell in cells) {
                    if (cell.Column < first.Column) first = cell;
                    if (cell.Column + cell.ColumnSpan > last.Column + last.ColumnSpan) last = cell;
                }
                double rowLeft = first.Column == 0 ? OuterHalfWidth(row, first.Column, rightSide: false) : 0D;
                double rowRight = last.Column + last.ColumnSpan >= columns ? OuterHalfWidth(row, last.Column, rightSide: true) : 0D;
                if (firstRow && first.Column == 0) { placement = rowLeft; firstRow = false; }
                left = Math.Max(left, rowLeft);
                right = Math.Max(right, rowRight);
            }
            var edges = new FloatingTableOutsideEdges(placement, left, right > 0D ? right : WordBorderlessFloatingTableRightEdge);
            floatingTableEdges.Remove(table);
            floatingTableEdges.Add(table, Tuple.Create(style, edges));
            return edges;

            double OuterHalfWidth(int row, int column, bool rightSide) {
                if (style.CellBorders == null || !style.CellBorders.TryGetValue((row, column), out PdfCellBorder? border))
                    return style.BorderColor.HasValue ? style.BorderWidth.ToPoints() / 2D : 0D;
                PdfCellBorderSide? side = rightSide
                    ? border.Right ? ResolveCellBorderSide(border.RightBorderSnapshot, border) : null
                    : border.Left ? ResolveCellBorderSide(border.LeftBorderSnapshot, border) : null;
                return IsRenderableCellBorderSide(side) ? side!.Width.ToPoints() / 2D : 0D;
            }
        }

        private static (double Left, double Right) GetFloatingTableTextDistances(PdfTablePosition position) {
            double left = position.DistanceLeft.ToPoints(), right = position.DistanceRight.ToPoints();
            return position.UsesWordOutsideEdges
                ? (Math.Max(left, WordMinimumFloatingTableTextDistance), Math.Max(right, WordMinimumFloatingTableTextDistance))
                : (left, right);
        }

        /// <summary>Returns the grid's left edge; alignment and offsets place the table's outside edges.</summary>
        private double PositionTableX(PdfTablePosition position, double tableWidth, TableBlock table, PdfTableStyle style) {
            var outside = GetFloatingTableOutsideEdges(position, table, style);
            return PositionTableX(position, tableWidth + outside.Placement + outside.Right) + outside.Placement;
        }

        /// <summary>The side a table stands on, which for the inside and the outside of a page changes with the page.</summary>
        private OfficeAlignment GetPageSideAlignment(PdfTablePosition position) =>
            !position.MirrorHorizontalOnEvenPages || PhysicalPageNumberForPosition % 2 != 0 ? position.HorizontalAlignment
                : position.HorizontalAlignment switch {
                    OfficeAlignment.Left => OfficeAlignment.Right,
                    OfficeAlignment.Right => OfficeAlignment.Left,
                    var other => other
                };

        private double PositionTableX(PdfTablePosition position, double tableWidth) {
            double left = position.HorizontalAnchor == PdfTableAnchor.Page ? 0
                : position.HorizontalAnchor == PdfTableAnchor.Margin ? PageAnchorOptions.MarginLeft.ToPoints() : currentOpts.MarginLeft.ToPoints();
            double available = position.HorizontalAnchor == PdfTableAnchor.Page ? PageAnchorOptions.PageWidth.ToPoints()
                : position.HorizontalAnchor == PdfTableAnchor.Margin ? PageAnchorOptions.PageWidth.ToPoints() - PageAnchorOptions.MarginLeft.ToPoints() - PageAnchorOptions.MarginRight.ToPoints() : width;
            OfficeAlignment horizontal = GetPageSideAlignment(position);
            if (position.AlignsInPageMargin && position.HorizontalAnchor == PdfTableAnchor.Page && horizontal != OfficeAlignment.Center) {
                double pageWidth = PageAnchorOptions.PageWidth.ToPoints();
                double marginLeft = PageAnchorOptions.MarginLeft.ToPoints();
                double marginRight = PageAnchorOptions.MarginRight.ToPoints();
                double offset = position.HorizontalOffset.ToPoints();
                // A left frame that would leave the page stops at its edge, after its offset;
                // the text beside it then clears the frame where it stands.
                return horizontal == OfficeAlignment.Right
                    ? Math.Min(pageWidth - marginRight, pageWidth - tableWidth) + offset
                    : Math.Max(0D, marginLeft - tableWidth + offset);
            }
            double alignment = horizontal == OfficeAlignment.Right ? available - tableWidth
                : horizontal == OfficeAlignment.Center ? (available - tableWidth) / 2 : 0;
            return left + alignment + position.HorizontalOffset.ToPoints();
        }

        /// <summary>The room a footer took from the bottom of the body frame, which margin-anchored floats may still use.</summary>
        private double GetRunningFooterRoom() {
            PdfCreateOptions anchorOptions = PageAnchorOptions;
            return anchorOptions.PageMarginsBeforeRunningContent is { } margins
                ? Math.Max(0D, anchorOptions.MarginBottom.ToPoints() - margins.Bottom.ToPoints()) : 0D;
        }

        private double PositionTableY(PdfTablePosition position, double tableHeight) {
            // Word anchors to the section margins, not to the body frame a tall header or footer leaves.
            PdfCreateOptions anchorOptions = PageAnchorOptions;
            OfficeInsets margins = anchorOptions.PageMarginsBeforeRunningContent ?? anchorOptions.Margins;
            tableHeight += position.BorderOutsets.Top + position.BorderOutsets.Bottom;
            double top = position.VerticalAnchor == PdfTableAnchor.Page ? currentOpts.PageHeight.ToPoints()
                : position.VerticalAnchor == PdfTableAnchor.Margin ? anchorOptions.PageHeight.ToPoints() - margins.Top.ToPoints() : y;
            double bottom = position.VerticalAnchor == PdfTableAnchor.Page ? 0
                : position.VerticalAnchor == PdfTableAnchor.Margin ? margins.Bottom.ToPoints() : currentOpts.MarginBottom.ToPoints();
            PdfTableVerticalAlignment vertical = position.VerticalAlignment;
            bool evenPage = PhysicalPageNumberForPosition % 2 == 0;
            if (vertical == PdfTableVerticalAlignment.Inside) vertical = evenPage ? PdfTableVerticalAlignment.Bottom : PdfTableVerticalAlignment.Top;
            else if (vertical == PdfTableVerticalAlignment.Outside) vertical = evenPage ? PdfTableVerticalAlignment.Top : PdfTableVerticalAlignment.Bottom;
            double alignment = vertical == PdfTableVerticalAlignment.Bottom ? top - bottom - tableHeight
                : vertical == PdfTableVerticalAlignment.Center ? (top - bottom - tableHeight) / 2 : 0;
            return top - alignment - position.VerticalOffset.ToPoints() - position.BorderOutsets.Top;
        }

        /// <summary>
        /// Places a Word table anchored to the page or its margins. Word first breaks the table as if it stood in the text,
        /// from the flow position to the end of the text area, and puts what that page holds of it at the table's own
        /// position, moved up where it would run past the page edge. Since Word 2013 layout, the rows that then stand below the text
        /// area go to the next page, apart from the first row or its first lines. Returns the lowest place the
        /// rows on this page may reach, or null when the page holds none of them.
        /// </summary>
        private double? PlaceSplitWordTable(PdfTablePosition position, PdfTableStyle style, double[] rowHeights, double rowGap, double flowTop, double bodyBottom,
            Func<int, double, double> measureSplitRow, double firstUnitHeight) {
            if (!position.UsesWordOutsideEdges || position.VerticalAnchor == PdfTableAnchor.Flow || isRunningContent) return null;
            double room = flowTop - bodyBottom - position.BorderOutsets.Bottom, height = 0D;
            // Rows from a page break on stand on the next page and move nothing here.
            int row = 0, rows = 1;
            while (rows < rowHeights.Length && !GetTableRowPageBreakBefore(style, rows)) rows++;
            for (; row < rows && height + rowHeights[row] <= room + .001D; row++)
                height += rowHeights[row] + GetTableRowGapAfter(row, rows, rowGap);
            bool whole = row >= rows;
            if (!whole) height += measureSplitRow(row, room - height);
            // Where not even the first row fits below the text, it stays on the page alone.
            if (height <= 0D) {
                if (firstUnitHeight > GetFullPageContentHeight()) return null;
                height = firstUnitHeight;
            }
            y = Math.Max(PositionTableY(position, height), height + position.BorderOutsets.Bottom);
            double end = y - height;
            if (position.SplitsAtTextBottom && end < bodyBottom - .001D) return Math.Max(end, Math.Min(bodyBottom, y - firstUnitHeight));
            return whole ? Math.Min(end, bodyBottom) : end;
        }

        /// <summary>The narrowest room beside a page-anchored table where Word lets the text before it run.</summary>
        private const double WordMinimumWidthBesideTable = 72D;

        /// <summary>
        /// Whether a table placed on the page covers paragraphs that already stand there and that would have no room left
        /// below it. Word then takes the table to the next page together with the text it is anchored to.
        /// </summary>
        private bool CoversEarlierParagraphs(PdfTablePosition position, IPdfBlock? precedingBlock, double left, double tableWidth, double height) {
            if (isRunningContent || activeColumnFlow != null || !position.WrapsText || KeepsFloatOnPage(position) ||
                position.VerticalAnchor == PdfTableAnchor.Flow) return false;
            if (precedingBlock is not (RichParagraphBlock or HeadingBlock or SpacerBlock { IsEmptyLine: true })) return false;
            double frameLeft = currentOpts.MarginLeft.ToPoints(), frameTop = GetCurrentFramePageStartY();
            if (left - frameLeft >= WordMinimumWidthBesideTable || frameLeft + width - left - tableWidth >= WordMinimumWidthBesideTable) return false;
            double top = PositionTableY(position, height);
            double covered = Math.Min(top, frameTop) - y;
            return covered > .001D && top - height - covered < FootnoteBodyBottom - .001D;
        }

        /// <summary>The block whose content stands right before the one at <paramref name="blockIndex"/>, floating tables aside.</summary>
        private IPdfBlock? GetPrecedingFlowBlock(IList<IPdfBlock> blocks, int blockIndex) {
            if (!_previousFlow.TryGetValue(blocks, out int[]? previous) || previous.Length != blocks.Count + 1) {
                _previousFlow.Remove(blocks);
                previous = new int[blocks.Count + 1];
                int last = -1;
                for (int i = 0; i < blocks.Count; i++) {
                    previous[i] = last;
                    if (!IsNonVisualFlowMarker(blocks[i]) && blocks[i] is not TableBlock { Style.Position: not null }) last = i;
                }
                previous[blocks.Count] = last;
                _previousFlow.Add(blocks, previous);
            }
            return previous[blockIndex] < 0 ? null : blocks[previous[blockIndex]];
        }

        private readonly System.Runtime.CompilerServices.ConditionalWeakTable<IList<IPdfBlock>, int[]> _previousFlow = new();

        private static bool KeepsFloatOnPage(PdfTablePosition position) =>
            position.StaysOnPage && position.VerticalAnchor != PdfTableAnchor.Flow;

        /// <summary>
        /// Adds the area text keeps clear of around a float. Word gives up on a frame that leaves no room for
        /// its own following text: that text would leave the page and take the frame along.
        /// </summary>
        private void AddFloatingTableRegion(PdfTablePosition position, double left, double right, double top, double bottom, double flowTop) {
            if (position.ClearsBothSides) {
                left = Math.Min(left, 0D);
                right = Math.Max(right, currentOpts.PageWidth.ToPoints());
            }
            if (KeepsFloatOnPage(position) && top >= flowTop - .001D && bottom <= currentOpts.MarginBottom.ToPoints() &&
                left <= currentOpts.MarginLeft.ToPoints() + .001D && right >= currentOpts.MarginLeft.ToPoints() + width - .001D) return;
            // A line of Word that ends exactly where the table starts already goes beside it.
            if (position.UsesWordOutsideEdges) top += WordFloatingTableContact;
            floatingTables.Add((currentPage, left, right, top, bottom, position.AllowOverlap));
        }

        /// <summary>The flow position after a float: text goes on below one that clears both of its sides.</summary>
        private double ResolveFlowAfterFloat(PdfTablePosition? position, double flowTop) {
            if (position is not { ClearsBothSides: true, WrapsText: true }) return flowTop;
            foreach (var region in floatingTables)
                if (ReferenceEquals(region.Page, currentPage) && region.Left <= 0D && region.Right >= currentOpts.PageWidth.ToPoints() &&
                    flowTop <= region.Top + .001D && flowTop > region.Bottom) flowTop = region.Bottom;
            return flowTop;
        }

        private void AvoidFloatingTable(PdfTablePosition position, double left, double tableWidth, double height) {
            bool moved;
            do {
                moved = false;
                foreach (var region in floatingTables) {
                    if ((position.AllowOverlap && region.AllowOverlap) || !ReferenceEquals(region.Page, currentPage) || left + tableWidth <= region.Left || left >= region.Right ||
                        y - height - position.BorderOutsets.Bottom >= region.Top - .001D || y + position.BorderOutsets.Top <= region.Bottom + .001D) continue;
                    y = region.Bottom - position.DistanceTop.ToPoints() - position.BorderOutsets.Top;
                    moved = true;
                }
            } while (moved);
        }

        private void ReserveFloatingTable(PdfTablePosition position, double left, double top, double tableWidth, double height, TableBlock table, PdfTableStyle style, double flowTop) {
            foreach (var capture in activeFloatingFlowCaptures)
                capture.PaintedRegions.Add(new PdfLayoutRegion(pages.Count + 1, left, top - height, tableWidth, height));
            floatingTables.RemoveAll(region => !ReferenceEquals(region.Page, currentPage));
            // Word lets other floats overlap a frame that text runs underneath.
            if (!position.WrapsText) return;
            var outside = GetFloatingTableOutsideEdges(position, table, style);
            var distance = GetFloatingTableTextDistances(position);
            AddFloatingTableRegion(position, left - outside.Left - distance.Left,
                left + tableWidth + outside.Right + distance.Right, top + position.DistanceTop.ToPoints() + position.BorderOutsets.Top,
                top - height - position.DistanceBottom.ToPoints() - position.BorderOutsets.Bottom, flowTop);
        }

        private bool HasFloatingTables => floatingTables.Any(region => ReferenceEquals(region.Page, currentPage));

        private void AvoidFloatingBlock(double height) {
            bool moved;
            do {
                moved = false;
                foreach (var region in floatingTables) {
                    if (!ReferenceEquals(region.Page, currentPage) || y <= region.Bottom || y - height >= region.Top ||
                        region.Right <= currentOpts.MarginLeft.ToPoints() || region.Left >= currentOpts.MarginLeft.ToPoints() + width) continue;
                    y = region.Bottom;
                    moved = true;
                }
            } while (moved);
        }
    }
}
