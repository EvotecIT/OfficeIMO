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
        PaintGrid? grid = PaintGrid.For(options);
        DrawHorizontal(frame.Top, top, -1D);
        DrawVertical(frame.Right, right, -1D);
        DrawHorizontal(frame.Bottom, bottom, 1D);
        DrawVertical(frame.Left, left, 1D);

        void DrawHorizontal(PdfCellBorderSide? side, double y, double inward) {
            // Lines that paint their own corners start from the middle of the lines they meet.
            bool corners = side != null && (PaintsCorners(side, grid) || PaintsStrokes(side, frame.Left, frame.Right, grid));
            DrawCellHBorder(sb, side, corners ? left : left - HalfWidth(frame.Left), corners ? right : right + HalfWidth(frame.Right), y, inward,
                leftSide: frame.Left, rightSide: frame.Right, grid: grid);
        }

        void DrawVertical(PdfCellBorderSide? side, double x, double inward) {
            bool corners = side != null && PaintsStrokes(side, frame.Top, frame.Bottom, grid);
            DrawCellVBorder(sb, side, x, corners ? top : top + HalfWidth(frame.Top), corners ? bottom : bottom - HalfWidth(frame.Bottom), inward,
                topSide: frame.Top, bottomSide: frame.Bottom, grid: grid);
        }

        static double HalfWidth(PdfCellBorderSide? side) => side == null ? 0D : side.Width.ToPoints() / 2D;
    }
}
