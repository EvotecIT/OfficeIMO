using System.Text;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static void AppendPageBorderFrame(StringBuilder sb, PdfCreateOptions options, PdfPageBorderFrame frame) {
        if (frame.Inner != null) AppendPageBorderFrame(sb, options, frame.Inner);
        double pageWidth = options.PageWidth.ToPoints(), pageHeight = options.PageHeight.ToPoints();
        // A pair is placed by its outer line. The page measures to the outside of the border, text to the inside.
        double Inset(PdfCellBorderSide? side, double space, double textEdge) {
            double half = HalfWidth(side);
            return frame.MeasuredFromText ? textEdge - space - half - GetCellBorderPairInset(side) : space + half;
        }
        double left = Inset(frame.Left, frame.Space.Left, options.MarginLeft.ToPoints());
        double right = pageWidth - Inset(frame.Right, frame.Space.Right, options.MarginRight.ToPoints());
        double top = pageHeight - Inset(frame.Top, frame.Space.Top, frame.HeaderDistance ?? options.MarginTop.ToPoints());
        double bottom = Inset(frame.Bottom, frame.Space.Bottom, frame.FooterDistance ?? options.MarginBottom.ToPoints());
        if (right <= left || top <= bottom) return;

        // Each line reaches the outside of the lines it meets, so wide borders have full corners.
        double x1 = left - HalfWidth(frame.Left), x2 = right + HalfWidth(frame.Right);
        double y1 = bottom - HalfWidth(frame.Bottom), y2 = top + HalfWidth(frame.Top);
        DrawCellHBorder(sb, frame.Top, x1, x2, top, -1D, leftSide: frame.Left, rightSide: frame.Right, grid: PaintGrid.For(options));
        DrawCellVBorder(sb, frame.Right, right, y2, y1, -1D, topSide: frame.Top, bottomSide: frame.Bottom, grid: PaintGrid.For(options));
        DrawCellHBorder(sb, frame.Bottom, x1, x2, bottom, 1D, leftSide: frame.Left, rightSide: frame.Right, grid: PaintGrid.For(options));
        DrawCellVBorder(sb, frame.Left, left, y2, y1, 1D, topSide: frame.Top, bottomSide: frame.Bottom, grid: PaintGrid.For(options));

        static double HalfWidth(PdfCellBorderSide? side) => side == null ? 0D : side.Width.ToPoints() / 2D;
    }
}
