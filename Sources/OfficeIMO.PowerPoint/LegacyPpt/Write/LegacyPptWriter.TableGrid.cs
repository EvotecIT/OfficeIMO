using OfficeIMO.Drawing;
using static OfficeIMO.PowerPoint.LegacyPpt.Internal.LegacyPptXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptWriter {
        /// <summary>
        /// The cells and lines of a native table in master units. A merged cell is one rectangle over the places it spans,
        /// and there are no lines inside it.
        /// </summary>
        private sealed class TableGrid {
            internal TableGrid(int[] columnWidths, int[] rowHeights, IReadOnlyList<TableGridCell> cells, TableGridCell[,] places) {
                RowHeights = rowHeights;
                ColumnLefts = Offsets(columnWidths);
                RowTops = Offsets(rowHeights);
                Cells = cells;
                var edges = new List<TableGridEdge>();
                int rows = rowHeights.Length, columns = columnWidths.Length;
                for (int row = 0; row <= rows; row++) {
                    for (int column = 0; column < columns; column++) {
                        TableGridCell? above = row == 0 ? null : places[row - 1, column];
                        TableGridCell? below = row == rows ? null : places[row, column];
                        if (ReferenceEquals(above, below)) continue;
                        edges.Add(new TableGridEdge(true, row, column, ColumnLefts[column], RowTops[row], columnWidths[column],
                            above == null ? below!.Borders.Top : above.Borders.Bottom,
                            below == null ? above!.Borders.Bottom : below.Borders.Top));
                    }
                }
                for (int column = 0; column <= columns; column++) {
                    for (int row = 0; row < rows; row++) {
                        TableGridCell? before = column == 0 ? null : places[row, column - 1];
                        TableGridCell? after = column == columns ? null : places[row, column];
                        if (ReferenceEquals(before, after)) continue;
                        edges.Add(new TableGridEdge(false, column, row, ColumnLefts[column], RowTops[row], rowHeights[row],
                            before == null ? after!.Borders.Left : before.Borders.Right,
                            after == null ? before!.Borders.Right : after.Borders.Left));
                    }
                }
                Edges = edges;
            }

            internal int[] RowHeights { get; }

            /// <summary>The left edge of each column, and after them the right edge of the table.</summary>
            internal int[] ColumnLefts { get; }

            /// <summary>The top edge of each row, and after them the bottom edge of the table.</summary>
            internal int[] RowTops { get; }

            internal IReadOnlyList<TableGridCell> Cells { get; }

            internal IReadOnlyList<TableGridEdge> Edges { get; }

            private static int[] Offsets(int[] sizes) {
                var offsets = new int[sizes.Length + 1];
                for (int index = 0; index < sizes.Length; index++) offsets[index + 1] = checked(offsets[index] + sizes[index]);
                return offsets;
            }
        }

        private sealed class TableGridCell {
            internal TableGridCell(PowerPointTableCell cell, int row, int column, int endRow, int endColumn, OfficeBorderBox borders) {
                Cell = cell;
                Row = row;
                Column = column;
                EndRow = endRow;
                EndColumn = endColumn;
                Borders = borders;
            }

            internal PowerPointTableCell Cell { get; }
            internal int Row { get; }
            internal int Column { get; }
            internal int EndRow { get; }
            internal int EndColumn { get; }
            internal OfficeBorderBox Borders { get; }
        }

        /// <summary>One side of a grid place, with the borders the cells on its two sides give it.</summary>
        private readonly struct TableGridEdge {
            internal TableGridEdge(bool isHorizontal, int boundary, int place, int left, int top, int length, OfficeBorderSide? first, OfficeBorderSide? second) {
                IsHorizontal = isHorizontal;
                Boundary = boundary;
                Place = place;
                Left = left;
                Top = top;
                Length = length;
                First = first;
                Second = second;
            }

            internal bool IsHorizontal { get; }

            /// <summary>The row or column the edge lies in front of.</summary>
            internal int Boundary { get; }

            /// <summary>The column or row the edge runs along.</summary>
            internal int Place { get; }

            internal int Left { get; }
            internal int Top { get; }
            internal int Length { get; }
            internal OfficeBorderSide? First { get; }
            internal OfficeBorderSide? Second { get; }

            /// <summary>The border that shows: the wider one, and of two equal ones that of the lower or right cell.</summary>
            internal OfficeBorderSide? Shared {
                get {
                    if (First?.IsVisible != true) return Second;
                    if (Second?.IsVisible != true) return First;
                    return TotalWidth(First.Value) > TotalWidth(Second.Value) ? First : Second;
                }
            }

            internal static double TotalWidth(OfficeBorderSide side) =>
                side.Width.ToPoints() * (side.LineKind == OfficeBorderLineKind.Double ? 3D : 1D);
        }

        /// <summary>The borders of a cell with their exact dashes, of which pictures need only the closest kind.</summary>
        private static OfficeBorderBox ReadTableCellBorders(PowerPointTable table, int row, int column) {
            OfficeBorderBox borders = PowerPointSlideImageRenderer.ResolveTableCellBordersForBinary(table, row, column);
            OfficeXmlNode properties = table.GetCell(row, column).Element.Child(A, "tcPr");
            return new OfficeBorderBox(Exact(borders.Left, "lnL"), Exact(borders.Top, "lnT"), Exact(borders.Right, "lnR"), Exact(borders.Bottom, "lnB"),
                borders.DiagonalDown, borders.DiagonalUp);

            OfficeBorderSide? Exact(OfficeBorderSide? side, string name) =>
                side is { IsVisible: true } border && PowerPointStrokeDash.Parse(properties.Child(A, name).Exists
                    ? properties.Child(A, name).Child(A, "prstDash").Attribute("val")
                    : PowerPointSlideImageRenderer.ResolveTableStyleDash(table, row, column, name)) is { } dash
                    ? new OfficeBorderSide(border.Color, border.Width, dash, border.LineKind, border.DoubleLineSeparation) : side;
        }

        private static bool TryReadTableGrid(PowerPointTable table, out TableGrid? grid, out string? reason) {
            grid = null;
            int rows = table.RowCount, columns = table.ColumnCount;
            if (rows <= 0 || columns <= 0
                || table.Width.ToEmus() <= 0L || table.Height.ToEmus() <= 0L) {
                reason = "A native binary table requires positive bounds, rows, and columns.";
                return false;
            }
            var columnWidths = new int[columns];
            for (int column = 0; column < columns; column++) {
                if (table.Columns[column].Width is not { } width || width.ToEmus() <= 0L
                    || (columnWidths[column] = ToMasterUnits(width.ToEmus())) <= 0) {
                    reason = "Every native binary table column requires a positive representable width.";
                    return false;
                }
            }
            var rowHeights = new int[rows];
            for (int row = 0; row < rows; row++) {
                if (table.Rows[row].Height is not { } height || height.ToEmus() <= 0L
                    || (rowHeights[row] = ToMasterUnits(height.ToEmus())) <= 0) {
                    reason = "Every native binary table row requires a positive representable height.";
                    return false;
                }
            }
            reason = "A native binary table requires a cell or a merged cell at every place of its grid.";
            foreach (OfficeXmlNode row in table.XmlElement.Child(A, "graphic").Path(A, "graphicData", "tbl").Children(A, "tr")) {
                if (row.Children(A, "tc").ToList().Count != columns) return false;
            }
            var places = new TableGridCell[rows, columns];
            var cells = new List<TableGridCell>();
            foreach ((int row, int column, PowerPointTableCell cell) in table.EnumerateAnchorCells()) {
                (int rowSpan, int columnSpan) = cell.Merge;
                var placed = new TableGridCell(cell, row, column, row + Math.Min(rows - row, Math.Max(1, rowSpan)),
                    column + Math.Min(columns - column, Math.Max(1, columnSpan)),
                    ReadTableCellBorders(table, row, column));
                for (int y = row; y < placed.EndRow; y++) {
                    for (int x = column; x < placed.EndColumn; x++) {
                        if (places[y, x] != null) return false;
                        places[y, x] = placed;
                    }
                }
                cells.Add(placed);
            }
            foreach (TableGridCell? place in places) {
                if (place == null) return false;
            }
            grid = new TableGrid(columnWidths, rowHeights, cells, places);
            reason = null;
            return true;
        }
    }
}
