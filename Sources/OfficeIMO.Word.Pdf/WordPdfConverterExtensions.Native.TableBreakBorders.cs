using System.Linq;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        /// <summary>
        /// Where a page ends inside a table, Word closes the table with its bottom border and opens it with its top border on
        /// the next page, in place of the border between the rows. Reads both sides for every row, exceptions of the row included.
        /// </summary>
        private static PdfCore.PdfTableBreakBorders? CreateNativeTableBreakBorders(WordTable table, OfficeXmlNode tableBorders, bool rowBorderExceptions) {
            TableLayout layout = TableLayoutCache.GetLayout(table);
            int rows = layout.Rows.Count;
            if (rows < 2) return null;
            var breaks = new PdfCore.PdfTableBreakBorders(rows);
            PdfCore.PdfCellBorderSide? top = CreateNativeCellBorderSide(tableBorders.WChild("top")), bottom = CreateNativeCellBorderSide(tableBorders.WChild("bottom"));
            for (int row = 0; row < rows; row++) {
                OfficeXmlNode exceptions = rowBorderExceptions && layout.Rows[row].Count > 0 ? GetNativeTableRowBorderExceptions(layout.Rows[row][0]) : default;
                if (exceptions.HasChildren()) {
                    OfficeXmlNode borders = MergeNativeTableBorders(tableBorders, ResolveNativeTableBorderColors(exceptions, table.Document));
                    breaks.Tops[row] = CreateNativeCellBorderSide(borders.WChild("top"));
                    breaks.Bottoms[row] = CreateNativeCellBorderSide(borders.WChild("bottom"));
                } else {
                    breaks.Tops[row] = top;
                    breaks.Bottoms[row] = bottom;
                }
            }
            return breaks;
        }

        private static OfficeXmlNode GetNativeTableRowBorderExceptions(WordTableCell cell) =>
            cell.Node().Ancestor(WordXml.W, "tr").WChild("tblPrEx").WChild("tblBorders");

        /// <summary>Measures the rows that can open or close a page, or drops the borders when every row keeps its usual ones there.</summary>
        private static void PrepareNativeTableBreakBorders(TableLayout layout, PdfCore.PdfTableStyle style, NativeTableRowRules rules, double[] topMargins) {
            if (style.BreakBorders is not { } breaks) return;
            int rows = layout.Rows.Count;
            var tops = new (double Thickest, double Outset)[rows];
            var bottoms = new double[rows];
            bool differs = false;
            MaterializeNativeTableBorderGrid(style, layout);
            var borders = new Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>();
            foreach (var cell in EnumerateNativeTableCellPositions(layout)) {
                PdfCore.PdfCellBorder? border = null;
                style.CellBorders?.TryGetValue((cell.Row, cell.Column), out border);
                // A cell without a line of its own still takes part in the closing and opening lines.
                border ??= new PdfCore.PdfCellBorder {
                    Color = null, Width = OfficeLength.Zero, Top = false, Right = false, Bottom = false, Left = false
                };
                borders[(cell.Row, cell.Column)] = border;
                bool ownTop = border.TopPriority == PdfCore.PdfCellBorderPriority.Cell, ownBottom = border.BottomPriority == PdfCore.PdfCellBorderPriority.Cell;
                PdfCore.PdfCellBorderSide? cellTop = GetNativeFrameSide(border, top: true), cellBottom = GetNativeFrameSide(border, top: false);
                int end = GetNativeCellEndRow(layout, cell.Cell, cell.Row);
                differs |= cell.Row > 0 && !ownTop && !IsSameNativeLine(cellTop, breaks.Tops[cell.Row]) ||
                    end < rows - 1 && !ownBottom && !IsSameNativeLine(cellBottom, breaks.Bottoms[end]);
                for (int row = cell.Row; row <= end; row++) {
                    if ((ownTop ? cellTop : breaks.Tops[row]) is { PaintThickness: > 0D } opening)
                        tops[row] = (Math.Max(tops[row].Thickest, opening.PaintThickness), Math.Max(tops[row].Outset, opening.Width.ToPoints() / 2D));
                    if ((ownBottom ? cellBottom : breaks.Bottoms[row]) is { PaintThickness: > 0D } closing)
                        bottoms[row] = Math.Max(bottoms[row], closing.PaintThickness);
                }
            }
            if (!differs) {
                style.BreakBorders = null;
                return;
            }

            for (int row = 0; row < rows; row++) {
                double margin = topMargins[row];
                breaks.TopOutsets[row] = tops[row].Outset;
                breaks.TopPaddings[row] = Math.Max(0D, InWholeTwips(tops[row].Thickest) + margin - tops[row].Outset);
                breaks.MinimumHeightShifts[row] = breaks.TopPaddings[row] - (rules.TextTop(row, margin) - rules.Above(row));
                // A set height counts from the usual line above the row; a thicker or thinner opening line is on top of it.
                breaks.FixedHeightShifts[row] = rules.Above(row) - tops[row].Outset + InWholeTwips(tops[row].Thickest) - InWholeTwips(rules.Thickness(row));
                breaks.RulesAbove[row] = rules.Above(row + 1);
                if (row < rows - 1) breaks.BottomRoom = Math.Max(breaks.BottomRoom, bottoms[row] - breaks.RulesAbove[row]);
            }
            style.CellBorders = borders;
            style.CollapseHorizontalCellBorders = true;
        }

        private static bool IsSameNativeLine(PdfCore.PdfCellBorderSide? first, PdfCore.PdfCellBorderSide? second) {
            bool visible = first is { PaintThickness: > 0D };
            if (visible != second is { PaintThickness: > 0D }) return false;
            return !visible || first!.Color == second!.Color && Math.Abs(first.Width.ToPoints() - second.Width.ToPoints()) < .001D &&
                first.DashStyle == second.DashStyle && first.LineStyle == second.LineStyle && first.GetStrokes().SequenceEqual(second.GetStrokes());
        }
    }
}
