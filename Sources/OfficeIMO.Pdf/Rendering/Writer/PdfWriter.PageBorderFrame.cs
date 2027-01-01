using System.Text;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static void AppendPageBorderFrame(StringBuilder sb, PdfCreateOptions options, PdfPageBorderFrame frame) {
        double pageWidth = options.PageWidth.ToPoints(), pageHeight = options.PageHeight.ToPoints();
        // A pair is placed by its outer line. The page measures to the outside of the border, text to the inside.
        double Inset(PdfCellBorderSide? side, double space, double textEdge) {
            double half = HalfWidth(side);
            return frame.MeasuredFromText ? textEdge - space - half - GetCellBorderPairInset(side) : space + half + (frame.HasShadow ? side?.PaintThickness ?? 0D : 0D);
        }
        double left = Inset(frame.Left, frame.Space.Left, options.MarginLeft.ToPoints());
        double right = pageWidth - Inset(frame.Right, frame.Space.Right, options.MarginRight.ToPoints());
        double top = pageHeight - Inset(frame.Top, frame.Space.Top, frame.HeaderDistance ?? options.MarginTop.ToPoints());
        double bottom = Inset(frame.Bottom, frame.Space.Bottom, frame.FooterDistance ?? options.MarginBottom.ToPoints());
        if (right <= left || top <= bottom) return;

        // Each line reaches the outside of the lines it meets, so wide borders have full corners.
        PaintGrid? grid = PaintGrid.For(options);
        if (frame.HasShadow) DrawShadow();
        DrawHorizontal(frame.Top, top, -1D);
        DrawVertical(frame.Right, right, -1D);
        DrawHorizontal(frame.Bottom, bottom, 1D);
        DrawVertical(frame.Left, left, 1D);

        // The shadow starts as far below the top and to the right of the left edge as it is wide.
        void DrawShadow() {
            double right2 = right + HalfWidth(frame.Right), bottom2 = bottom - HalfWidth(frame.Bottom);
            double across = frame.Right?.PaintThickness ?? 0D, down = frame.Bottom?.PaintThickness ?? 0D;
            // It reaches under the outer line, so that rounding leaves no gap between them.
            if (across > 0D) Fill(frame.Right!, right2 - Under(frame.Right!), bottom2 - down, across + Under(frame.Right!), top + HalfWidth(frame.Top) - across - bottom2 + down);
            if (down > 0D) Fill(frame.Bottom!, left - HalfWidth(frame.Left) + down, bottom2 - down, right2 - left + HalfWidth(frame.Left) - down, down + Under(frame.Bottom!));

            static double Under(PdfCellBorderSide side) => side.GetStrokes()[side.GetStrokes().Length - 1] / 2D;
        }

        void Fill(PdfCellBorderSide side, double x, double y, double width, double height) {
            if (width <= 0D || height <= 0D) return;
            grid?.Align(ref x, ref y, ref width, ref height);
            new ContentStreamBuilder(sb).SaveState().FillColor(side.Color!.Value).Rectangle(x, y, width, height).FillPath().RestoreState();
        }

        void DrawHorizontal(PdfCellBorderSide? side, double y, double inward) {
            if (side?.Ornament is { } ornament) {
                new PageBorderPatternSide(sb, side.Color!.Value, ornament, side.Width.ToPoints(), true, y - inward * HalfWidth(side), inward,
                    left - HalfWidth(frame.Left), right + HalfWidth(frame.Right), ornament == frame.Left?.Ornament, ornament == frame.Right?.Ornament).Draw();
                return;
            }
            // Lines that paint their own corners start from the middle of the lines they meet.
            bool corners = side != null && (PaintsCorners(side, grid) || PaintsStrokes(side, frame.Left, frame.Right, grid));
            DrawCellHBorder(sb, side, corners ? left : left - HalfWidth(frame.Left), corners ? right : right + HalfWidth(frame.Right), y, inward,
                leftSide: frame.Left, rightSide: frame.Right, grid: grid);
        }

        void DrawVertical(PdfCellBorderSide? side, double x, double inward) {
            if (side?.Ornament is { } ornament) {
                bool topCorner = ornament == frame.Top?.Ornament, bottomCorner = ornament == frame.Bottom?.Ornament;
                // Next to a line of another kind the pattern ends where that line begins.
                new PageBorderPatternSide(sb, side.Color!.Value, ornament, side.Width.ToPoints(), false, x - inward * HalfWidth(side), inward,
                    topCorner ? top + HalfWidth(frame.Top) : top + HalfWidth(frame.Top) - (frame.Top?.PaintThickness ?? 0D),
                    bottomCorner ? bottom - HalfWidth(frame.Bottom) : bottom - HalfWidth(frame.Bottom) + (frame.Bottom?.PaintThickness ?? 0D),
                    topCorner, bottomCorner).Draw();
                return;
            }
            bool corners = side != null && PaintsStrokes(side, frame.Top, frame.Bottom, grid);
            DrawCellVBorder(sb, side, x, corners ? top : top + HalfWidth(frame.Top), corners ? bottom : bottom - HalfWidth(frame.Bottom), inward,
                topSide: frame.Top, bottomSide: frame.Bottom, grid: grid);
        }

        static double HalfWidth(PdfCellBorderSide? side) => side == null ? 0D : side.Width.ToPoints() / 2D;
    }
}
