namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>The width between a cell's margins, and how far the inside of its borders lies beyond them.</summary>
    private readonly record struct CellAnchorArea(double Width, double Left, double Right);

    private static CellAnchorArea GetTableCellAnchorArea(TableCellLayout cell, double contentWidth) =>
        new(contentWidth, cell.AnchorOutsets.Left, cell.AnchorOutsets.Right);

    private static (double Left, double Right) GetTableCellAnchorOutsets(PdfTableStyle? style, int row, int column) {
        const double probe = 1000D;
        if (style == null) return default;
        TableCellContentFrame inside = GetTableCellShadingClip(style, GetTableCellInkClipFrame(style, row, column, 0D, 0D, probe, probe));
        // Margins that count from the inside of the borders get the width of those borders when the table is laid out.
        (double left, double right) = style.CellPaddingFromBorderInterior && style.CellBorders != null &&
            style.CellBorders.TryGetValue((row, column), out PdfCellBorder? border) && border is { PaintInsideFrame: true }
                ? (GetCellBorderInsideThickness(border, right: false), GetCellBorderInsideThickness(border, right: true)) : (0D, 0D);
        return (GetTableCellPaddingLeft(style, row, column) + left - inside.Left,
            GetTableCellPaddingRight(style, row, column) + right - (probe - inside.Left - inside.Width));
    }

    /// <summary>
    /// The left side of a drawing from the start of its cell's content. Word keeps a drawing that text wraps around between
    /// the borders of its cell, at the left one when it is wider than the cell.
    /// </summary>
    private static double ResolveCellAnchorLeft(PdfCellAnchor anchor, CellAnchorArea area, double offset, bool wraps) {
        (double origin, double room) = anchor.Frame switch {
            PdfCellAnchorFrame.Cell => (-area.Left, area.Left + area.Width + area.Right),
            PdfCellAnchorFrame.LeftMargin => (-area.Left, area.Left),
            PdfCellAnchorFrame.RightMargin => (area.Width, area.Right),
            _ => (0D, area.Width)
        };
        double left = anchor.Alignment is { } share
            ? origin + anchor.ExtentLeft + share * (room - anchor.ExtentLeft - anchor.Width - anchor.ExtentRight) : origin + offset;
        return wraps ? Math.Max(anchor.ExtentLeft - area.Left, Math.Min(left, area.Width + area.Right - anchor.ExtentRight - anchor.Width)) : left;
    }

    /// <summary>The upper side of a wrapped drawing from the top of its cell's content, which lies at zero with positions growing upward.</summary>
    private static double ResolveCellAnchorTop(PdfCellAnchor anchor, PdfAnchoredImagePosition position, double lineTop, double spaceAbove) =>
        Math.Min(-anchor.ExtentTop, (anchor.FromContentTop ? 0D : position.FirstLineY ? lineTop : lineTop + spaceAbove) - position.Y);

    private sealed partial class LayoutContext {
        /// <summary>The cell whose drawings are painted. The rise is how far text that went around a drawing moved down after the drawing was placed.</summary>
        private sealed record PaintedCellAnchorArea(CellAnchorArea Area, double ContentTop, double RowTop, double Rise);

        private PaintedCellAnchorArea? paragraphCanvasCell;

        /// <summary>Measures the boxes that resize to their text before the rows that hold them are laid out.</summary>
        private void MeasureCellDrawings(TableBlock table) {
            foreach (PdfTableCell cell in table.Cells.SelectMany(row => row))
                foreach (PdfCanvasBlock? canvas in cell.Paragraphs.Select(paragraph => paragraph.AnchoredCanvas)
                    .Concat(cell.Blocks.OfType<RichParagraphBlock>().Select(paragraph => paragraph.Style?.AnchoredCanvas)))
                    foreach (PdfCanvasCellAnchorItem item in canvas?.Items.OfType<PdfCanvasCellAnchorItem>() ?? Enumerable.Empty<PdfCanvasCellAnchorItem>())
                        if (item.Wrapped is { FittedContent: not null } wrapped) wrapped.FittedBox = GetAnchoredItemBox(wrapped);
        }

        private void RenderCellAnchoredDrawing(PdfCanvasCellAnchorItem item) {
            if (paragraphCanvasCell is not { } cell || paragraphCanvasLeft is not { } contentLeft) {
                RenderCanvasItems(item.Items);
                return;
            }
            var previous = (paragraphCanvasLeft, paragraphCanvasTop, paragraphCanvasLineTop, paragraphCanvasSpaceAbove);
            try {
                PdfCellAnchor anchor = item.Anchor;
                double top = anchor.OutsideCell ? cell.RowTop : cell.ContentTop;
                if (anchor.OutsideCell || anchor.FromContentTop)
                    (paragraphCanvasTop, paragraphCanvasLineTop, paragraphCanvasSpaceAbove) = (top, top, 0D);
                if (anchor.OutsideCell) paragraphCanvasLeft = null;
                else if (item.Wrapped is { Position: var position }) {
                    double offset = position.X - position.AuthoredLeftMargin;
                    paragraphCanvasLeft = contentLeft + ResolveCellAnchorLeft(anchor, cell.Area, offset, wraps: true) - offset;
                    double lineTop = (paragraphCanvasTop ?? y) + (anchor.FromContentTop ? 0D : cell.Rise) - cell.ContentTop;
                    double above = paragraphCanvasSpaceAbove;
                    paragraphCanvasTop = cell.ContentTop + ResolveCellAnchorTop(anchor, position, lineTop, above) + position.Y - (position.FirstLineY ? 0D : above);
                } else paragraphCanvasLeft = contentLeft + ResolveCellAnchorLeft(anchor, cell.Area, 0D, wraps: false);
                RenderCanvasItems(item.Items);
            } finally { (paragraphCanvasLeft, paragraphCanvasTop, paragraphCanvasLineTop, paragraphCanvasSpaceAbove) = previous; }
        }
    }
}
