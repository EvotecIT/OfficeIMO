using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>Resolves authored border conflicts before measuring cells, retaining full-width winners for paint.</summary>
    private CollapsedTableBorderLayout? ResolveCollapsedTableBorderLayout(
        IElement table,
        HtmlRenderBoxStyle tableStyle,
        IReadOnlyList<TableFormattingRow> rows,
        int columnCount,
        double contentWidth,
        int legacyBorderWidth) {
        if (tableStyle.BorderCollapse != "collapse" || rows.Count == 0 || columnCount <= 0) return null;
        int cellCount = 0;
        for (int index = 0; index < rows.Count; index++) cellCount += rows[index].Cells.Count;
        var winners = new CollapsedBorderGrid(rows.Count, columnCount, cellCount);
        var cells = new CollapsedTableCells(cellCount);
        int sourceOrder = 0;
        bool rtl = tableStyle.Direction == "rtl";
        AddHorizontalBorderRange(winners, 0, 0, columnCount, tableStyle.Borders.Top, CollapsedBorderOrigin.Table, ref sourceOrder);
        AddHorizontalBorderRange(winners, rows.Count, 0, columnCount, tableStyle.Borders.Bottom, CollapsedBorderOrigin.Table, ref sourceOrder);
        AddVerticalBorderRange(winners, rtl ? columnCount : 0, 0, rows.Count, tableStyle.Borders.Left, CollapsedBorderOrigin.Table, ref sourceOrder);
        AddVerticalBorderRange(winners, rtl ? 0 : columnCount, 0, rows.Count, tableStyle.Borders.Right, CollapsedBorderOrigin.Table, ref sourceOrder);
        AddCollapsedColumnBorders(winners, table, tableStyle, rows.Count, columnCount, contentWidth, ref sourceOrder);
        AddCollapsedRowGroupBorders(winners, rows, columnCount, rtl, ref sourceOrder);

        var occupancy = new int[columnCount];
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            CheckCancellation();
            TableFormattingRow row = rows[rowIndex];
            HtmlRenderBorderEdges rowBorders = row.Style.Borders;
            AddHorizontalBorderRange(winners, rowIndex, 0, columnCount, rowBorders.Top, CollapsedBorderOrigin.Row, ref sourceOrder);
            AddHorizontalBorderRange(winners, rowIndex + 1, 0, columnCount, rowBorders.Bottom, CollapsedBorderOrigin.Row, ref sourceOrder);
            AddVerticalBorderRange(winners, rtl ? columnCount : 0, rowIndex, rowIndex + 1, rowBorders.Left, CollapsedBorderOrigin.Row, ref sourceOrder);
            AddVerticalBorderRange(winners, rtl ? 0 : columnCount, rowIndex, rowIndex + 1, rowBorders.Right, CollapsedBorderOrigin.Row, ref sourceOrder);
            int column = 0;
            foreach (TableFormattingCell cell in row.Cells) {
                int requestedSpan = Math.Min(cell.ColumnSpan, columnCount);
                column = FindAvailableColumn(occupancy, column, requestedSpan);
                if (column >= columnCount) break;
                int span = Math.Max(1, Math.Min(requestedSpan, columnCount - column));
                int rowSpan = ReadRowSpan(cell.RowSpan, rows, rowIndex);
                cells.Add(cell, new CollapsedTableCellPlacement(rowIndex, column, span, rowSpan));
                HtmlRenderBorderEdges cellBorders = ResolveTableCellFallbackBorders(
                    ReadFormattingCellStyle(cell, contentWidth), legacyBorderWidth);
                for (int segment = column; segment < column + span; segment++) {
                    AddCollapsedBorderCandidate(winners, new CollapsedBorderKey(true, rowIndex, segment),
                        cellBorders.Top, CollapsedBorderOrigin.Cell, sourceOrder++, column, rowIndex);
                    AddCollapsedBorderCandidate(winners, new CollapsedBorderKey(true, rowIndex + rowSpan, segment),
                        cellBorders.Bottom, CollapsedBorderOrigin.Cell, sourceOrder++, column, rowIndex);
                }
                for (int segment = rowIndex; segment < rowIndex + rowSpan; segment++) {
                    AddCollapsedBorderCandidate(winners, new CollapsedBorderKey(false, rtl ? column + span : column, segment),
                        cellBorders.Left, CollapsedBorderOrigin.Cell, sourceOrder++, column, rowIndex);
                    AddCollapsedBorderCandidate(winners, new CollapsedBorderKey(false, rtl ? column : column + span, segment),
                        cellBorders.Right, CollapsedBorderOrigin.Cell, sourceOrder++, column, rowIndex);
                }
                for (int occupied = column; occupied < column + span; occupied++) {
                    occupancy[occupied] = Math.Max(occupancy[occupied], rowSpan);
                }
                column += span;
            }
            DecrementOccupancy(occupancy);
        }

        // Rows and tracks contribute only at cell edges. Their declarations
        // must not draw grid lines through a spanning cell's interior.
        foreach (CollapsedTableCellPlacement cell in cells.Placements) {
            for (int boundary = cell.RowIndex + 1; boundary < cell.RowIndex + cell.RowSpan; boundary++) {
                for (int segment = cell.Column; segment < cell.Column + cell.Span; segment++) {
                    CheckCancellation();
                    ChargeLayoutOperation("collapsed-table-span-edge");
                    winners.Remove(new CollapsedBorderKey(true, boundary, segment));
                }
            }
            for (int boundary = cell.Column + 1; boundary < cell.Column + cell.Span; boundary++) {
                for (int segment = cell.RowIndex; segment < cell.RowIndex + cell.RowSpan; segment++) {
                    CheckCancellation();
                    ChargeLayoutOperation("collapsed-table-span-edge");
                    winners.Remove(new CollapsedBorderKey(false, boundary, segment));
                }
            }
        }

        winners.Complete();

        for (int index = 0; index < cells.Placements.Count; index++) {
            CheckCancellation();
            CollapsedTableCellPlacement cell = cells.Placements[index];
            cells.SetInsets(index, new HtmlRenderBorderInsets(
                MaximumCollapsedBorderLayoutWidth(winners, true, cell.RowIndex, cell.Column, cell.Column + cell.Span) / 2D,
                MaximumCollapsedBorderLayoutWidth(winners, false, rtl ? cell.Column : cell.Column + cell.Span, cell.RowIndex, cell.RowIndex + cell.RowSpan) / 2D,
                MaximumCollapsedBorderLayoutWidth(winners, true, cell.RowIndex + cell.RowSpan, cell.Column, cell.Column + cell.Span) / 2D,
                MaximumCollapsedBorderLayoutWidth(winners, false, rtl ? cell.Column + cell.Span : cell.Column, cell.RowIndex, cell.RowIndex + cell.RowSpan) / 2D));
        }
        return new CollapsedTableBorderLayout(winners, cells,
            ResolveCollapsedTablePerimeterInsets(winners, 0, rows.Count, columnCount, rtl));
    }

    /// <summary>Resolves half borders around a table or a contiguous range of its rows.</summary>
    private static HtmlRenderBorderInsets ResolveCollapsedTablePerimeterInsets(
        CollapsedBorderGrid winners,
        int firstRow,
        int endRow,
        int columnCount,
        bool rtl) => new HtmlRenderBorderInsets(
            MaximumCollapsedBorderLayoutWidth(winners, true, firstRow, 0, columnCount) / 2D,
            MaximumCollapsedBorderLayoutWidth(winners, false, rtl ? 0 : columnCount, firstRow, endRow) / 2D,
            MaximumCollapsedBorderLayoutWidth(winners, true, endRow, 0, columnCount) / 2D,
            MaximumCollapsedBorderLayoutWidth(winners, false, rtl ? columnCount : 0, firstRow, endRow) / 2D);

    private static double MaximumCollapsedBorderLayoutWidth(
        CollapsedBorderGrid winners,
        bool horizontal,
        int boundary,
        int start,
        int end) {
        double width = 0D;
        for (int segment = start; segment < end; segment++) {
            if (winners.TryGetBorder(new CollapsedBorderKey(horizontal, boundary, segment), out HtmlRenderBorderSide winner)) {
                width = Math.Max(width, winner.LayoutWidth);
            }
        }
        return width;
    }

    /// <summary>A single conflict-resolution result reused by layout and paint for the supplied physical row sequence.</summary>
    private sealed class CollapsedTableBorderLayout {
        internal CollapsedTableBorderLayout(
            CollapsedBorderGrid winners,
            CollapsedTableCells cells,
            HtmlRenderBorderInsets tableInsets) {
            Winners = winners;
            Cells = cells;
            TableInsets = tableInsets;
        }

        internal CollapsedBorderGrid Winners { get; }
        internal CollapsedTableCells Cells { get; }
        internal HtmlRenderBorderInsets TableInsets { get; }
    }

    /// <summary>Retains logical cell placement without conflating anonymous cells that share a source element.</summary>
    private readonly struct CollapsedTableCellPlacement {
        internal CollapsedTableCellPlacement(int rowIndex, int column, int span, int rowSpan) {
            RowIndex = rowIndex;
            Column = column;
            Span = span;
            RowSpan = rowSpan;
        }

        internal int RowIndex { get; }
        internal int Column { get; }
        internal int Span { get; }
        internal int RowSpan { get; }
    }
}
