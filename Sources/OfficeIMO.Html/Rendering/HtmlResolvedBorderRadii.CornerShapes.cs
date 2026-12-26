using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal readonly partial struct HtmlResolvedBorderRadii {
    private const int CornerSegments = 32;

    internal bool HasCornerShapes => _curvatures != null;

    /// <summary>Applies <c>corner-shape</c> curvatures. A square corner is a corner without a radius.</summary>
    internal HtmlResolvedBorderRadii WithCornerShapes(double[]? curvatures) {
        if (curvatures == null || IsZero) return this;
        double Radius(double radius, int corner) => double.IsPositiveInfinity(curvatures[corner]) ? 0D : radius;
        return new HtmlResolvedBorderRadii(
            Radius(TopLeftX, 0), Radius(TopLeftY, 0),
            Radius(TopRightX, 1), Radius(TopRightY, 1),
            Radius(BottomRightX, 2), Radius(BottomRightY, 2),
            Radius(BottomLeftX, 3), Radius(BottomLeftY, 3),
            curvatures);
    }

    // Moving an edge changes the radius so that the middle of the corner moves by the same distance as the edges.
    private HtmlResolvedBorderRadii OffsetShaped(double left, double top, double right, double bottom, double targetWidth, double targetHeight) {
        double[] curvatures = _curvatures!;
        double Offset(double radius, double amount, int corner) => radius <= 0D ? 0D : Math.Max(0D, radius + amount * OffsetFactor(curvatures[corner]));
        return new HtmlResolvedBorderRadii(
            Offset(TopLeftX, left, 0), Offset(TopLeftY, top, 0),
            Offset(TopRightX, right, 1), Offset(TopRightY, top, 1),
            Offset(BottomRightX, right, 2), Offset(BottomRightY, bottom, 2),
            Offset(BottomLeftX, left, 3), Offset(BottomLeftY, bottom, 3),
            curvatures).Normalize(targetWidth, targetHeight);
    }

    private static double OffsetFactor(double curvature) {
        if (double.IsNegativeInfinity(curvature)) return 0D;
        double depth = 1D - UnitPoint(curvature, 0.5D).X;
        return depth <= 0.0001D ? 0D : (1D - Math.Sqrt(0.5D)) / depth;
    }

    private IReadOnlyList<OfficePathCommand> CreateShapedPathCommands(double width, double height) {
        var commands = new List<OfficePathCommand>(CornerSegments * 4 + 6);
        for (int corner = 0; corner < 4; corner++)
            foreach (OfficePoint point in CreateCorner((corner + 1) % 4, width, height))
                commands.Add(commands.Count == 0 ? OfficePathCommand.MoveTo(point.X, point.Y) : OfficePathCommand.LineTo(point.X, point.Y));
        commands.Add(OfficePathCommand.Close());
        return commands;
    }

    /// <summary>
    /// Points of one corner, clockwise around the box; the middle point is the middle of the corner. Corners are numbered
    /// as in border-radius.
    /// </summary>
    internal OfficePoint[] CreateCorner(int corner, double width, double height) {
        bool left = corner is 0 or 3, top = corner is 0 or 1;
        double radiusX = corner switch { 0 => TopLeftX, 1 => TopRightX, 2 => BottomRightX, _ => BottomLeftX };
        double radiusY = corner switch { 0 => TopLeftY, 1 => TopRightY, 2 => BottomRightY, _ => BottomLeftY };
        double centerX = left ? radiusX : width - radiusX, centerY = top ? radiusY : height - radiusY;
        double curvature = _curvatures == null ? HtmlCssCornerShapeParser.Round : _curvatures[corner];
        int segments = radiusX <= 0D || radiusY <= 0D ? 2 : CornerSegments;
        var points = new OfficePoint[segments + 1];
        for (int index = 0; index <= segments; index++) {
            // Top-left and bottom-right corners run from the vertical edge to the horizontal one.
            double ratio = index / (double)segments;
            OfficePoint unit = UnitPoint(curvature, left == top ? 1D - ratio : ratio);
            points[index] = new OfficePoint(centerX + (left ? -radiusX : radiusX) * unit.X, centerY + (top ? -radiusY : radiusY) * unit.Y);
        }
        return points;
    }

    // From the horizontal edge (0, 1) to the vertical edge (1, 0) of a corner whose tip is (1, 1).
    private static OfficePoint UnitPoint(double curvature, double ratio) {
        if (curvature < 0D) {
            OfficePoint mirrored = UnitPoint(-curvature, 1D - ratio);
            return new OfficePoint(1D - mirrored.X, 1D - mirrored.Y);
        }
        if (ratio <= 0D) return new OfficePoint(0D, 1D);
        if (ratio >= 1D) return new OfficePoint(1D, 0D);
        double power = double.IsPositiveInfinity(curvature) ? 0D : Math.Pow(2D, 1D - curvature), angle = ratio * Math.PI / 2D;
        return new OfficePoint(Math.Pow(Math.Sin(angle), power), Math.Pow(Math.Cos(angle), power));
    }
}
