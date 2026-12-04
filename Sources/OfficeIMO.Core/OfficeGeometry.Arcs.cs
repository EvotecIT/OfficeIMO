namespace OfficeIMO.Drawing;

internal static partial class OfficeGeometry {
    private const double MaxCubicArcSegmentRadians = Math.PI / 2D;
    private const int MaxCubicArcSegments = 4096;

    /// <summary>
    /// Converts an elliptical arc into cubic Bezier path commands, excluding the current move point.
    /// </summary>
    /// <param name="start">Current path point. It must represent the point at <paramref name="startRadians"/> on the ellipse.</param>
    /// <param name="radiusX">Horizontal ellipse radius.</param>
    /// <param name="radiusY">Vertical ellipse radius.</param>
    /// <param name="startRadians">Start angle in radians, using the renderer's y-down coordinate system.</param>
    /// <param name="sweepRadians">Sweep angle in radians. Positive values sweep clockwise in y-down coordinates.</param>
    /// <returns>Cubic Bezier commands that approximate the requested arc.</returns>
    public static List<OfficePathCommand> CreateEllipticalArcCubicBezierCommands(
        OfficePoint start,
        double radiusX,
        double radiusY,
        double startRadians,
        double sweepRadians) {
        if (!IsFinite(radiusX) || radiusX <= 0D || !IsFinite(radiusY) || radiusY <= 0D) {
            throw new ArgumentOutOfRangeException(nameof(radiusX), "Arc radii must be positive finite values.");
        }

        if (!IsFinite(startRadians) || !IsFinite(sweepRadians)) {
            throw new ArgumentOutOfRangeException(nameof(startRadians), "Arc angles must be finite values.");
        }

        var commands = new List<OfficePathCommand>();
        if (Math.Abs(sweepRadians) < GeometryTolerance) {
            return commands;
        }

        double centerX = start.X - (Math.Cos(startRadians) * radiusX);
        double centerY = start.Y - (Math.Sin(startRadians) * radiusY);
        double requestedSegments = Math.Ceiling(Math.Abs(sweepRadians) / MaxCubicArcSegmentRadians);
        if (requestedSegments > MaxCubicArcSegments) {
            throw new ArgumentOutOfRangeException(
                nameof(sweepRadians),
                $"Arc sweeps cannot require more than {MaxCubicArcSegments} cubic segments.");
        }
        // Pieces break at the axis extremes (multiples of a quarter turn), so each piece stays inside one quadrant.
        // Its control points then lie inside the bounding box of the true arc, and path bounds match the curve.
        const double QuarterTurn = Math.PI / 2D;
        double direction = sweepRadians > 0D ? 1D : -1D;
        double endRadians = startRadians + sweepRadians;
        double boundaryIndex = direction > 0D
            ? Math.Floor((startRadians / QuarterTurn) + GeometryTolerance) + 1D
            : Math.Ceiling((startRadians / QuarterTurn) - GeometryTolerance) - 1D;
        double segmentStart = startRadians;
        for (int i = 0; i <= MaxCubicArcSegments; i++) {
            double boundary = (boundaryIndex + (direction * i)) * QuarterTurn;
            bool last = direction > 0D ? boundary >= endRadians - GeometryTolerance : boundary <= endRadians + GeometryTolerance;
            double segmentEnd = last ? endRadians : boundary;
            commands.Add(CreateEllipticalArcCubic(centerX, centerY, radiusX, radiusY, segmentStart, segmentEnd));
            if (last) break;
            segmentStart = segmentEnd;
        }

        return commands;
    }

    private static OfficePathCommand CreateEllipticalArcCubic(double centerX, double centerY, double radiusX, double radiusY,
        double segmentStart, double segmentEnd) {
        OfficePoint startPoint = CreateEllipsePoint(centerX, centerY, radiusX, radiusY, segmentStart);
        OfficePoint endPoint = CreateEllipsePoint(centerX, centerY, radiusX, radiusY, segmentEnd);
        double controlScale = 4D / 3D * Math.Tan((segmentEnd - segmentStart) / 4D);
        OfficePoint startTangent = CreateEllipseTangent(radiusX, radiusY, segmentStart);
        OfficePoint endTangent = CreateEllipseTangent(radiusX, radiusY, segmentEnd);
        return OfficePathCommand.CubicBezierTo(
            new OfficePoint(startPoint.X + (controlScale * startTangent.X), startPoint.Y + (controlScale * startTangent.Y)),
            new OfficePoint(endPoint.X - (controlScale * endTangent.X), endPoint.Y - (controlScale * endTangent.Y)),
            endPoint);
    }

    /// <summary>
    /// Creates a closed circular sector (pie slice) or, with a positive inner radius, an annular sector (doughnut
    /// slice), with both arcs drawn as cubic Béziers.
    /// </summary>
    /// <param name="centerX">Circle center X coordinate.</param>
    /// <param name="centerY">Circle center Y coordinate.</param>
    /// <param name="outerRadius">Outer radius.</param>
    /// <param name="innerRadius">Inner radius; zero or less draws a pie slice from the center.</param>
    /// <param name="startRadians">Start angle in radians, y-down.</param>
    /// <param name="sweepRadians">Sweep angle in radians.</param>
    public static List<OfficePathCommand> CreateCircularSectorPathCommands(
        double centerX,
        double centerY,
        double outerRadius,
        double innerRadius,
        double startRadians,
        double sweepRadians) {
        OfficePoint outerStart = CreateEllipsePoint(centerX, centerY, outerRadius, outerRadius, startRadians);
        var commands = new List<OfficePathCommand>();
        if (innerRadius > 0D) {
            double endRadians = startRadians + sweepRadians;
            commands.Add(OfficePathCommand.MoveTo(outerStart));
            commands.AddRange(CreateEllipticalArcCubicBezierCommands(outerStart, outerRadius, outerRadius, startRadians, sweepRadians));
            OfficePoint innerEnd = CreateEllipsePoint(centerX, centerY, innerRadius, innerRadius, endRadians);
            commands.Add(OfficePathCommand.LineTo(innerEnd));
            commands.AddRange(CreateEllipticalArcCubicBezierCommands(innerEnd, innerRadius, innerRadius, endRadians, -sweepRadians));
        } else {
            commands.Add(OfficePathCommand.MoveTo(centerX, centerY));
            commands.Add(OfficePathCommand.LineTo(outerStart));
            commands.AddRange(CreateEllipticalArcCubicBezierCommands(outerStart, outerRadius, outerRadius, startRadians, sweepRadians));
        }

        commands.Add(OfficePathCommand.Close());
        return commands;
    }

    private static OfficePoint CreateEllipsePoint(double centerX, double centerY, double radiusX, double radiusY, double angleRadians) =>
        new OfficePoint(
            centerX + (Math.Cos(angleRadians) * radiusX),
            centerY + (Math.Sin(angleRadians) * radiusY));

    private static OfficePoint CreateEllipseTangent(double radiusX, double radiusY, double angleRadians) =>
        new OfficePoint(
            -Math.Sin(angleRadians) * radiusX,
            Math.Cos(angleRadians) * radiusY);
}
