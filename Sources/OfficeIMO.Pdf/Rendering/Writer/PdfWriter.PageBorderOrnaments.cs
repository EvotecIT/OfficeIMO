using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// Draws one side of a page border as a pattern. Places in it are given as the distance along the side, from the left or
    /// from the top, and as the depth from the outer edge of the border, both as fractions of its thickness.
    /// </summary>
    private readonly record struct PageBorderPatternSide(StringBuilder Sb, OfficeColor Color, PdfPageBorderOrnament Ornament,
        double Size, bool Horizontal, double Outer, double Inward, double Start, double End, bool StartCorner, bool EndCorner) {
        // Along the side coordinates grow to the right or down the page.
        private double Along => Horizontal ? 1D : -1D;

        // A bottom or right side shows what the pattern has on its inner half further up or to the left.
        private bool Mirrored => Horizontal ? Inward > 0D : Inward < 0D;

        internal void Draw() {
            if (Size <= 0D || (End - Start) * Along <= 0D) return;
            new ContentStreamBuilder(Sb).SaveState();
            switch (Ornament.Pattern) {
                case PdfPageBorderPattern.Wave: DrawWave(0D, Size); break;
                case PdfPageBorderPattern.DoubleWave:
                    DrawWave(0D, Size * .45D);
                    DrawWave(Size * .55D, Size);
                    break;
                case PdfPageBorderPattern.ThinLines: DrawBand(0D, Hairline); DrawBand(1D - Hairline, 1D); break;
                case PdfPageBorderPattern.WideInner: DrawBand(0D, Hairline); DrawBand(.4D, 1D); break;
                case PdfPageBorderPattern.WideMiddle: DrawBand(0D, Hairline); DrawBand(.28D, .71D); DrawBand(1D - Hairline, 1D); break;
                case PdfPageBorderPattern.WideOuter: DrawBand(0D, .6D); DrawBand(1D - Hairline, 1D); break;
                case PdfPageBorderPattern.HollowDots: DrawBarWithHoles(); break;
                default: DrawTiles(); break;
            }
            new ContentStreamBuilder(Sb).RestoreState();
        }

        // About as thin as the lines Word draws around and between the shapes of a border of this size.
        private double Hairline => Math.Max(.15D, Size / 75D) / Size;

        private double CornerLength => Size * Along;

        /// <summary>A line along the whole side. In a corner the horizontal lines run through and the others end at them.</summary>
        private void DrawBand(double from, double to) {
            double cut = Size * (Horizontal ? from : to) * Along;
            FillRectangle(Start + (StartCorner ? cut : 0D), End - (EndCorner ? cut : 0D), from * Size, to * Size);
        }

        private void DrawWave(double from, double to) {
            double line = Math.Min(.5D, (to - from) / 3D), high = from + line / 2D, low = to - line / 2D;
            double start = Start + (StartCorner ? high * Along : 0D), end = End - (EndCorner ? high * Along : 0D);
            int count = Repeats(Math.Abs(end - start), nearest: true);
            double half = (end - start) / count / 2D;
            var content = new ContentStreamBuilder(Sb).StrokeColor(Color).LineWidth(line).LineJoin(1).LineCap(1);
            for (int index = 0; index <= count * 2; index++) {
                (double x, double y) = At(start + half * index, index % 2 == 0 ? high : low);
                if (index == 0) content.MoveTo(x, y);
                else content.LineTo(x, y);
            }
            content.StrokePath();
        }

        private int Repeats(double length, bool nearest = false) {
            double count = Ornament.Period > 0D ? length / Ornament.Period : 1D;
            return (int)Math.Min(MaximumRepeats, Math.Max(1D, nearest ? Math.Round(count) : Math.Floor(count + .0001D)));
        }

        // A page has room for far fewer repeats of the thinnest border.
        private const double MaximumRepeats = 10_000D;

        private void DrawTiles() {
            double start = Start + (StartCorner ? CornerLength : 0D), end = End - (EndCorner ? CornerLength : 0D);
            if ((end - start) * Along > 0D) {
                int count = Repeats(Math.Abs(end - start));
                double length = (end - start) / count;
                for (int index = 0; index < count; index++) DrawTile(start + length * index, length);
            }
            switch (Ornament.Pattern) {
                case PdfPageBorderPattern.CheckedBar:
                    DrawBand(0D, Hairline); DrawBand(CheckedBarOuter, CheckedBarOuter + Hairline);
                    DrawBand(CheckedBarInner - Hairline, CheckedBarInner); DrawBand(1D - Hairline, 1D);
                    break;
                case PdfPageBorderPattern.Checkers: DrawBand(0D, Hairline); DrawBand(1D - Hairline, 1D); break;
            }
            if (StartCorner) DrawCorner(Start, atStart: true);
            if (EndCorner) DrawCorner(End, atStart: false);
        }

        private const double CheckedBarOuter = .22D, CheckedBarInner = .83D;

        private void DrawTile(double start, double length) {
            switch (Ornament.Pattern) {
                case PdfPageBorderPattern.SlantedDashDot:
                    FillSlanted(start, length, 0D, .54D);
                    FillSlanted(start, length, .72D, .8D);
                    break;
                case PdfPageBorderPattern.Dashes: FillPart(start, length, .2D, .8D, 0D, .5D); break;
                case PdfPageBorderPattern.HollowDashes: FrameRectangle(start + length * .16D, start + length * .84D, .01D, .46D); break;
                case PdfPageBorderPattern.Checkers:
                    FillPart(start, length, 0D, .5D, Mirrored ? .5D : 0D, Mirrored ? 1D : .5D);
                    FillPart(start, length, .5D, 1D, Mirrored ? 0D : .5D, Mirrored ? .5D : 1D);
                    break;
                // The squares go on alternating around the corners.
                case PdfPageBorderPattern.CheckedBar:
                    bool first = Horizontal != Mirrored;
                    FillPart(start, length, first ? 0D : .5D, first ? .5D : 1D, CheckedBarOuter, CheckedBarInner);
                    break;
                default: DrawSpot(start + length / 2D); break;
            }
        }

        /// <summary>A corner belongs to the horizontal side, except the half of a checked bar that turns into a vertical one.</summary>
        private void DrawCorner(double edge, bool atStart) {
            double toward = atStart ? Along : -Along;
            if (Ornament.Pattern == PdfPageBorderPattern.CheckedBar) {
                // The filled half lies on the side whose next square is empty.
                bool filled = Horizontal ? atStart == Mirrored : atStart != Mirrored;
                if (!filled) return;
                FillPolygon((edge + CheckedBarOuter * Size * toward, CheckedBarOuter), (edge + CheckedBarInner * Size * toward, CheckedBarInner),
                    (edge + Size * toward, CheckedBarInner), (edge + Size * toward, CheckedBarOuter));
                return;
            }
            if (!Horizontal) return;
            switch (Ornament.Pattern) {
                case PdfPageBorderPattern.Dashes:
                    FillRectangle(edge, edge + Size * toward, 0D, Size / 2D);
                    FillRectangle(edge, edge + Size / 2D * toward, Size / 2D, Size);
                    break;
                case PdfPageBorderPattern.HollowDashes: DrawHollowCorner(edge, toward); break;
                case PdfPageBorderPattern.Checkers:
                    double left = atStart ? edge : edge - Size;
                    DrawTile(left, Size);
                    break;
                case PdfPageBorderPattern.Dots or PdfPageBorderPattern.Squares or PdfPageBorderPattern.HollowSquares or PdfPageBorderPattern.Diamonds:
                    DrawSpot(edge + Size / 2D * toward);
                    break;
            }
        }

        private void DrawSpot(double center) {
            const double half = 1D / 6D, diamond = .375D;
            switch (Ornament.Pattern) {
                case PdfPageBorderPattern.Squares: FillRectangle(center - half * Size * Along, center + half * Size * Along, Size / 3D, Size * 2D / 3D); break;
                case PdfPageBorderPattern.HollowSquares: FrameRectangle(center - half * Size * Along, center + half * Size * Along, 1D / 3D, 2D / 3D); break;
                case PdfPageBorderPattern.Diamonds:
                    FillPolygon((center - diamond * Size, .5D), (center, .5D - diamond), (center + diamond * Size, .5D), (center, .5D + diamond));
                    break;
                case PdfPageBorderPattern.Dots:
                    var content = new ContentStreamBuilder(Sb).FillColor(Color);
                    AppendCircle(content, center, DotRadius);
                    content.FillPath();
                    break;
            }
        }

        /// <summary>A filled bar with round holes. The corners belong to the horizontal bars.</summary>
        private void DrawBarWithHoles() {
            double start = Start + (StartCorner ? CornerLength : 0D), end = End - (EndCorner ? CornerLength : 0D);
            var content = new ContentStreamBuilder(Sb).FillColor(Color);
            double from = Horizontal ? Start : start, to = Horizontal ? End : end;
            if ((to - from) * Along <= 0D) return;
            AppendPolygon(content, (from, 0D), (to, 0D), (to, 1D), (from, 1D));
            if ((end - start) * Along > 0D) {
                int count = Repeats(Math.Abs(end - start));
                for (int index = 0; index < count; index++) AppendCircle(content.PathSeparator(), start + (end - start) * (index + .5D) / count, DotRadius);
            }
            if (Horizontal && StartCorner) AppendCircle(content.PathSeparator(), Start + Size / 2D, DotRadius);
            if (Horizontal && EndCorner) AppendCircle(content.PathSeparator(), End - Size / 2D, DotRadius);
            content.FillPath(OfficeFillRule.EvenOdd);
        }

        private const double DotRadius = .145D;

        private void DrawHollowCorner(double edge, double toward) {
            double line = Math.Max(.15D, Size / 75D), near = line / 2D, far = Size * .89D, middle = Size * .46D;
            var content = new ContentStreamBuilder(Sb).StrokeColor(Color).LineWidth(line);
            bool first = true;
            foreach ((double along, double depth) in new[] { (near, near), (far, near), (far, middle), (middle, middle), (middle, far), (near, far) }) {
                (double x, double y) = At(edge + along * toward, depth);
                if (first) content.MoveTo(x, y);
                else content.LineTo(x, y);
                first = false;
            }
            content.ClosePath().StrokePath();
        }

        private void FillSlanted(double start, double length, double from, double to) {
            const double slant = .2D, high = .22D, low = .78D;
            FillPolygon((start + length * (from + slant), high), (start + length * (to + slant), high), (start + length * to, low), (start + length * from, low));
        }

        private void FillPart(double start, double length, double from, double to, double depthFrom, double depthTo) =>
            FillRectangle(start + length * from, start + length * to, depthFrom * Size, depthTo * Size);

        private void FillRectangle(double from, double to, double depthFrom, double depthTo) {
            (double x1, double y1) = At(from, depthFrom);
            (double x2, double y2) = At(to, depthTo);
            new ContentStreamBuilder(Sb).FillColor(Color).Rectangle(Math.Min(x1, x2), Math.Min(y1, y2), Math.Abs(x2 - x1), Math.Abs(y2 - y1)).FillPath();
        }

        private void FrameRectangle(double from, double to, double depthFrom, double depthTo) {
            double line = Math.Max(.15D, Size / 75D), half = line / 2D;
            (double x1, double y1) = At(from, depthFrom * Size);
            (double x2, double y2) = At(to, depthTo * Size);
            new ContentStreamBuilder(Sb).StrokeColor(Color).LineWidth(line)
                .Rectangle(Math.Min(x1, x2) + half, Math.Min(y1, y2) + half, Math.Abs(x2 - x1) - line, Math.Abs(y2 - y1) - line).StrokePath();
        }

        private void FillPolygon(params (double Along, double Depth)[] points) {
            var content = new ContentStreamBuilder(Sb).FillColor(Color);
            AppendPolygon(content, points);
            content.FillPath();
        }

        private void AppendPolygon(ContentStreamBuilder content, params (double Along, double Depth)[] points) {
            for (int index = 0; index < points.Length; index++) {
                (double x, double y) = At(points[index].Along, points[index].Depth * Size);
                if (index == 0) content.MoveTo(x, y);
                else content.LineTo(x, y);
            }
            content.ClosePath();
        }

        private void AppendCircle(ContentStreamBuilder content, double center, double radius) {
            (double x, double y) = At(center, Size / 2D);
            double r = radius * Size, k = r * .5522847498D;
            content.MoveTo(x + r, y).CubicTo(x + r, y + k, x + k, y + r, x, y + r).CubicTo(x - k, y + r, x - r, y + k, x - r, y)
                .CubicTo(x - r, y - k, x - k, y - r, x, y - r).CubicTo(x + k, y - r, x + r, y - k, x + r, y).ClosePath();
        }

        private (double X, double Y) At(double along, double depth) =>
            Horizontal ? (along, Outer + Inward * depth) : (Outer + Inward * depth, along);
    }
}
