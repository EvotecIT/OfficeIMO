namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        // What floats in the ordered cell being measured, or null when its text needs to clear nothing.
        private OrderedCellFloats? orderedCellFloats;
        private int _floatingCellDepth;
        // The width the text of an ordered cell that does not wrap is broken at.
        private double? orderedCellNoWrapWidth;

        /// <summary>Follows the depth of an ordered cell's content while the tables and drawings that float in it are placed.</summary>
        private sealed class OrderedCellFloats {
            private int measured;
            private double depth;
            public OrderedCellFloats(TableCellTextExclusions exclusions, double leftPadding, double rightPadding) {
                Exclusions = exclusions; LeftPadding = leftPadding; RightPadding = rightPadding;
            }
            public TableCellTextExclusions Exclusions { get; }
            public double LeftPadding { get; }
            public double RightPadding { get; }
            /// <summary>The number of blocks placed so far, which tells the floats of one pass from those of the next.</summary>
            public int Index { get; set; }
            public List<(int Unit, double Top, double Bottom)> Tables { get; } = new();
            public double MeasureDepth(List<FootnoteUnit> units) {
                for (; measured < units.Count; measured++) depth += units[measured].Height;
                return depth;
            }
            /// <summary>Counts room of a panel around blocks whose units do not hold it yet.</summary>
            public void AddPanelRoom(List<FootnoteUnit> units, double height) => depth = MeasureDepth(units) + height;
        }

        /// <summary>Lays out an ordered cell, again while the drawings and tables that float in it still move its text.</summary>
        private List<FootnoteUnit> MeasureOrderedCellBlocks(IPdfBlock[] blocks, double width, double leftPadding, double rightPadding, CellAnchorArea area, double? noWrapWidth) {
            var units = new List<FootnoteUnit>();
            OrderedCellFloats? outer = orderedCellFloats;
            double? outerNoWrapWidth = orderedCellNoWrapWidth;
            orderedCellNoWrapWidth = noWrapWidth;
            TableCellTextExclusions? exclusions = blocks.Any(block => block is TableBlock { Style.Position: not null } ||
                block is RichParagraphBlock paragraph && paragraph.Style?.AnchoredCanvas != null)
                // Repeating inner layout at every level multiplies the number of passes.
                ? new(area, currentOpts.UsesWord2010PictureLayout, singlePass: _floatingCellDepth > 0) : null;
            if (exclusions != null) _floatingCellDepth++;
            try {
                while (true) {
                    orderedCellFloats = exclusions == null ? null : new OrderedCellFloats(exclusions, leftPadding, rightPadding);
                    AppendFootnoteUnits(blocks, 0D, width, Array.Empty<FootnotePanel>(), units);
                    if (exclusions?.StartNextPass() != true) break;
                    units = new List<FootnoteUnit>();
                }
                if (exclusions?.KeepsFirstPlacement == true)
                    currentOpts.AddLayoutDiagnostic("nested-cell-float-placement", "Table",
                        "A nested cell drawing kept its first placement.", PdfLayoutDiagnosticKind.SimplifiedContent,
                        lossKind: OfficeConversionLossKind.None);
                if (orderedCellFloats is { } floats) {
                    // The row holds what floats in it.
                    double depth = floats.MeasureDepth(units);
                    if (exclusions!.Depth > depth + .001D) units.Add(new FootnoteUnit { Advance = exclusions.Depth - depth });
                    foreach ((int unit, double top, double bottom) in floats.Tables) KeepFloatingTableWithText(units, unit, top, bottom);
                }
            } finally {
                if (exclusions != null) _floatingCellDepth--;
                (orderedCellFloats, orderedCellNoWrapWidth) = (outer, outerNoWrapWidth);
            }
            return units;
        }

        // A floating table stays in one piece, so the text beside it stays on its page while a page can hold both.
        // The text beside it starts before its anchor when its place is measured from the top of the cell.
        private static void KeepFloatingTableWithText(List<FootnoteUnit> units, int unit, double top, double bottom) {
            double depth = 0D;
            int start = 0;
            while (start < unit && depth + units[start].Height <= top + .001D) depth += units[start++].Height;
            if (start == unit) {
                // Its place can also be beside text after its anchor.
                int later = unit;
                double below = depth;
                while (later < units.Count - 1 && below + units[later].Height <= top + .001D) below += units[later++].Height;
                if (below > depth) (start, depth) = (later, below);
            }
            units[unit].FloatStart = start;
            int end = start;
            while (end < units.Count && (end == start || depth < bottom - .001D)) depth += units[end++].Height;
            AddFootnoteKeepRange(units, start, end, relaxIfOversized: true);
        }

        /// <summary>
        /// Floats a nested table in its cell. Word measures an offset from the page or the margin from the top of the
        /// cell's content, and an offset from the text from the paragraph the table is anchored to. Returns false for a
        /// table no page holds in one piece, which stays in the flow.
        /// </summary>
        private bool TryAppendFloatingCellTable(TableBlock table, PdfTablePosition position, double frameWidth, List<FootnoteUnit> units) {
            if (orderedCellFloats is not { } floats || GetTableColumnCount(table) == 0) return false;
            PreparedTableGeometry geometry = PrepareTableGeometry(table, PreparePairedTableBorders(table, WithoutFlowSpacing(table.Style!)), frameWidth);
            double height = position.BorderOutsets.Top + GetTableRowsHeight(geometry.Rows.Heights, 0, table.Rows.Count, geometry.Gap) +
                position.BorderOutsets.Bottom;
            if (height > GetFullPageContentHeight()) return false;
            TableFragmentPlan? plan = PlanTableFragment(geometry, null, double.PositiveInfinity, double.PositiveInfinity);
            if (plan == null || plan.Continues) return false;
            FloatingTableOutsideEdges outside = GetFloatingTableOutsideEdges(position, table, geometry.Style);
            bool fromPage = position.HorizontalAnchor == PdfTableAnchor.Page;
            double origin = fromPage ? -floats.LeftPadding : 0D;
            double room = frameWidth + (fromPage ? floats.LeftPadding + floats.RightPadding : 0D) - outside.Placement - geometry.Width - outside.Right;
            OfficeAlignment horizontal = GetPageSideAlignment(position);
            double left = origin + position.HorizontalOffset.ToPoints() + outside.Placement +
                (horizontal == OfficeAlignment.Right ? room : horizontal == OfficeAlignment.Center ? room / 2D : 0D);
            double depth = floats.MeasureDepth(units);
            double placedDepth = floats.Exclusions.GetPlacedDepth(floats.Index, depth);
            double top = (position.VerticalAnchor == PdfTableAnchor.Flow ? placedDepth : 0D) + position.VerticalOffset.ToPoints();
            // A nested cell cannot replay its preceding text on every enclosing layout pass.
            // Keep the table's horizontal placement but start its exclusion below that text.
            if (_floatingCellDepth > 1 && top < depth + position.DistanceTop.ToPoints() - .001D) {
                top = depth + position.DistanceTop.ToPoints();
                currentOpts.AddLayoutDiagnostic("nested-cell-float-placement", "Table",
                    "A nested floating table moved below preceding text to avoid covering it.",
                    PdfLayoutDiagnosticKind.SimplifiedContent, lossKind: OfficeConversionLossKind.None);
            }
            (double distanceLeft, double distanceRight) = GetFloatingTableTextDistances(position);
            floats.Exclusions.Add(new TextExclusionBounds(left - outside.Left - distanceLeft,
                left + geometry.Width + outside.Right + distanceRight, position.DistanceTop.ToPoints() - top,
                -top - height - position.DistanceBottom.ToPoints(), PdfImageTextWrapKind.Square), floats.Index++, depth, top + height);
            floats.Tables.Add((units.Count, position.VerticalAnchor == PdfTableAnchor.Flow ? placedDepth : top, top + height));
            units.Add(new FootnoteUnit { FloatingTable = plan, X = left, Rise = depth - top - position.BorderOutsets.Top });
            return true;
        }
    }
}
