namespace OfficeIMO.Drawing;

internal static class OfficeLineMarkerGeometry {
    /// <summary>Finds exact marker directions without flattening the painted path.</summary>
    internal static bool TryEndpoints(OfficeShape shape, out OfficePoint start, out OfficePoint startOutward, out OfficePoint end, out OfficePoint endOutward) {
        start = end = startOutward = endOutward = default;
        if (shape.Kind == OfficeShapeKind.Path) {
            if (!OfficePathGeometry.TryOpenMarkerEndpoints(shape.PathCommands, out start, out var inwardStart, out end, out var inwardEnd)) return false;
            startOutward = new(-inwardStart.X, -inwardStart.Y);
            endOutward = new(-inwardEnd.X, -inwardEnd.Y);
            return true;
        }
        if (shape.Kind != OfficeShapeKind.Line || shape.Points.Count < 2) return false;
        start = shape.Points[0]; end = shape.Points[shape.Points.Count - 1];
        startOutward = new(start.X - end.X, start.Y - end.Y);
        endOutward = new(-startOutward.X, -startOutward.Y);
        return startOutward.X != 0 || startOutward.Y != 0;
    }

    private static IReadOnlyList<OfficePoint> CreatePolygonContour(OfficeLineMarker? marker, OfficePoint tip, OfficePoint lineDirection) {
        if (marker == null || marker.Kind == OfficeLineMarkerKind.None) {
            return Array.Empty<OfficePoint>();
        }

        double length = Math.Sqrt((lineDirection.X * lineDirection.X) + (lineDirection.Y * lineDirection.Y));
        if (length <= 0D || double.IsNaN(length) || double.IsInfinity(length)) {
            return Array.Empty<OfficePoint>();
        }

        double ux = lineDirection.X / length;
        double uy = lineDirection.Y / length;
        double px = -uy;
        double py = ux;
        double markerLength = marker.Length;
        double halfWidth = marker.Width / 2D;

        OfficePoint back = new OfficePoint(tip.X - (ux * markerLength), tip.Y - (uy * markerLength));
        OfficePoint baseLeft = new OfficePoint(back.X + (px * halfWidth), back.Y + (py * halfWidth));
        OfficePoint baseRight = new OfficePoint(back.X - (px * halfWidth), back.Y - (py * halfWidth));

        switch (marker.Kind) {
            case OfficeLineMarkerKind.Diamond:
                OfficePoint center = new OfficePoint(tip.X - (ux * markerLength / 2D), tip.Y - (uy * markerLength / 2D));
                return new[] {
                    tip,
                    new OfficePoint(center.X + (px * halfWidth), center.Y + (py * halfWidth)),
                    back,
                    new OfficePoint(center.X - (px * halfWidth), center.Y - (py * halfWidth))
                };
            case OfficeLineMarkerKind.Oval:
                // Ovals are curves; see CreateContourCommands.
                return Array.Empty<OfficePoint>();
            case OfficeLineMarkerKind.Stealth:
                OfficePoint inset = new OfficePoint(tip.X - (ux * markerLength * 0.62D), tip.Y - (uy * markerLength * 0.62D));
                return new[] {
                    tip,
                    baseLeft,
                    inset,
                    baseRight
                };
            case OfficeLineMarkerKind.Arrow:
                return new[] { baseLeft, tip, baseRight };
            case OfficeLineMarkerKind.Triangle:
            default:
                return new[] {
                    tip,
                    baseLeft,
                    baseRight
                };
        }
    }

    /// <summary>
    /// Creates the marker outline as path commands. Straight-sided markers are polygons; an oval marker is an ellipse
    /// drawn with cubic Béziers. Every marker except the open arrow ends with a close command.
    /// </summary>
    internal static IReadOnlyList<OfficePathCommand> CreateContourCommands(OfficeLineMarker? marker, OfficePoint tip, OfficePoint lineDirection) {
        if (marker?.Kind == OfficeLineMarkerKind.Oval) {
            double length = Math.Sqrt((lineDirection.X * lineDirection.X) + (lineDirection.Y * lineDirection.Y));
            if (length <= 0D || double.IsNaN(length) || double.IsInfinity(length)) return Array.Empty<OfficePathCommand>();
            double ux = lineDirection.X / length, uy = lineDirection.Y / length;
            return CreateOvalCommands(tip, ux, uy, -uy, ux, marker.Length, marker.Width / 2D);
        }

        IReadOnlyList<OfficePoint> points = CreatePolygonContour(marker, tip, lineDirection);
        if (points.Count < 3) return Array.Empty<OfficePathCommand>();
        var commands = new List<OfficePathCommand>(points.Count + 1) { OfficePathCommand.MoveTo(points[0]) };
        for (int i = 1; i < points.Count; i++) commands.Add(OfficePathCommand.LineTo(points[i]));
        if (marker!.Kind != OfficeLineMarkerKind.Arrow) commands.Add(OfficePathCommand.Close());
        return commands;
    }

    // The oval is the image of a unit circle under the marker frame, so the circle's quarter cubics map exactly.
    private static IReadOnlyList<OfficePathCommand> CreateOvalCommands(OfficePoint tip, double ux, double uy, double px, double py, double markerLength, double halfWidth) {
        const double k = 0.5522847498307936D;
        double centerX = tip.X - (ux * markerLength / 2D);
        double centerY = tip.Y - (uy * markerLength / 2D);
        double radiusX = markerLength / 2D;
        OfficePoint Map(double along, double across) => new OfficePoint(
            centerX + (ux * along * radiusX) + (px * across * halfWidth),
            centerY + (uy * along * radiusX) + (py * across * halfWidth));
        return new[] {
            OfficePathCommand.MoveTo(Map(1D, 0D)),
            OfficePathCommand.CubicBezierTo(Map(1D, k), Map(k, 1D), Map(0D, 1D)),
            OfficePathCommand.CubicBezierTo(Map(-k, 1D), Map(-1D, k), Map(-1D, 0D)),
            OfficePathCommand.CubicBezierTo(Map(-1D, -k), Map(-k, -1D), Map(0D, -1D)),
            OfficePathCommand.CubicBezierTo(Map(k, -1D), Map(1D, -k), Map(1D, 0D)),
            OfficePathCommand.Close()
        };
    }
}
