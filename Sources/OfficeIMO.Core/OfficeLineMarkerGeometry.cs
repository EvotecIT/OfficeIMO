namespace OfficeIMO.Drawing;

internal static class OfficeLineMarkerGeometry {
    /// <summary>Finds exact marker directions without flattening the painted path.</summary>
    internal static bool TryEndpoints(OfficeShape shape, out OfficePoint start, out OfficePoint startOutward, out OfficePoint end, out OfficePoint endOutward) {
        start = end = startOutward = endOutward = default;
        if (shape.Kind == OfficeShapeKind.Path) {
            if (!OfficePathGeometry.TryOpenMarkerEndpoints(shape.PathCommands, out start, out var inwardStart, out end, out var inwardEnd)) return false;
            startOutward = new(-inwardStart.X, -inwardStart.Y);
            endOutward = new(-inwardEnd.X, -inwardEnd.Y);
            if (IsSingleOpenContour(shape.PathCommands)) {
                Turn(shape.StrokeEndMarker, shape.PathCommands, ref endOutward);
                if (shape.StrokeStartMarker?.LineInset > 0D) Turn(shape.StrokeStartMarker, Reverse(shape.PathCommands), ref startOutward);
            }
            return true;
        }
        if (shape.Kind != OfficeShapeKind.Line || shape.Points.Count < 2) return false;
        start = shape.Points[0]; end = shape.Points[shape.Points.Count - 1];
        startOutward = new(start.X - end.X, start.Y - end.Y);
        endOutward = new(-startOutward.X, -startOutward.Y);
        return startOutward.X != 0 || startOutward.Y != 0;

        // A marker longer than the last piece of its line points from where the line enters it.
        static void Turn(OfficeLineMarker? marker, IReadOnlyList<OfficePathCommand> commands, ref OfficePoint outward) {
            if (marker == null || !(marker.LineInset > 0D)) return;
            int piece = FindEntry(commands, marker.LineInset, out OfficePoint entry);
            OfficePoint tip = commands[commands.Count - 1].Point;
            if (piece < commands.Count - 1 && !tip.Equals(entry)) outward = new OfficePoint(tip.X - entry.X, tip.Y - entry.Y);
        }
    }

    private static bool IsSingleOpenContour(IReadOnlyList<OfficePathCommand> commands) =>
        commands.Count > 1 && !commands.Skip(1).Any(command => command.Kind is OfficePathCommandKind.MoveTo or OfficePathCommandKind.Close);

    /// <summary>
    /// The piece of a line on which it comes within <paramref name="reach"/> of its last point for good, and the point where it does.
    /// Piece 0 stands for a line that lies within reach as a whole.
    /// </summary>
    private static int FindEntry(IReadOnlyList<OfficePathCommand> commands, double reach, out OfficePoint entry) {
        int piece = commands.Count - 1;
        OfficePoint tip = commands[piece].Point;
        while (piece > 0 && IsWithin(commands[piece - 1].Point) && (commands[piece].Kind == OfficePathCommandKind.LineTo || IsWithin(commands[piece].ControlPoint1) &&
            (commands[piece].Kind == OfficePathCommandKind.QuadraticBezierTo || IsWithin(commands[piece].ControlPoint2)))) piece--;
        entry = commands[piece].Point;
        if (piece > 0 && commands[piece].Kind == OfficePathCommandKind.LineTo) {
            OfficePoint from = commands[piece - 1].Point;
            double x = entry.X - from.X, y = entry.Y - from.Y, left = from.X - tip.X, top = from.Y - tip.Y;
            double a = x * x + y * y, b = left * x + top * y, c = left * left + top * top - reach * reach;
            double share = (-b - Math.Sqrt(Math.Max(0D, b * b - a * c))) / a;
            if (share > 0D && share < 1D) entry = new OfficePoint(from.X + x * share, from.Y + y * share);
        }
        return piece;

        bool IsWithin(OfficePoint point) => (point.X - tip.X) * (point.X - tip.X) + (point.Y - tip.Y) * (point.Y - tip.Y) <= reach * reach;
    }

    private static List<OfficePathCommand> Reverse(IReadOnlyList<OfficePathCommand> commands) {
        var reversed = new List<OfficePathCommand>(commands.Count) { OfficePathCommand.MoveTo(commands[commands.Count - 1].Point) };
        for (int index = commands.Count - 1; index > 0; index--) {
            OfficePoint point = commands[index - 1].Point;
            reversed.Add(commands[index].Kind switch {
                OfficePathCommandKind.CubicBezierTo => OfficePathCommand.CubicBezierTo(commands[index].ControlPoint2, commands[index].ControlPoint1, point),
                OfficePathCommandKind.QuadraticBezierTo => OfficePathCommand.QuadraticBezierTo(commands[index].ControlPoint1, point),
                _ => OfficePathCommand.LineTo(point)
            });
        }
        return reversed;
    }

    /// <summary>
    /// The shape whose open line stops before its end points where a marker asks for it. Markers keep the end points of
    /// the original shape. A curve's last piece moves back along its own direction, and a line that its markers cover is not drawn. The line of a filled path is shortened
    /// alone: <paramref name="fill"/> is then the fill with its full area, to paint below the returned line.
    /// </summary>
    internal static OfficeShape TrimLine(OfficeShape shape, out OfficeShape? fill) {
        fill = null;
        double startInset = shape.StrokeStartMarker?.LineInset ?? 0D, endInset = shape.StrokeEndMarker?.LineInset ?? 0D;
        if (startInset <= 0D && endInset <= 0D || !TryEndpoints(shape, out _, out OfficePoint startOutward, out _, out OfficePoint endOutward)) return shape;
        if (shape.Kind == OfficeShapeKind.Line) {
            OfficePoint start = Inward(startOutward, startInset), end = Inward(endOutward, endInset);
            OfficePoint first = shape.Points[0], last = shape.Points[shape.Points.Count - 1];
            double length = Math.Sqrt((last.X - first.X) * (last.X - first.X) + (last.Y - first.Y) * (last.Y - first.Y));
            // Markers that cover the whole line leave nothing of it to draw.
            if (startInset + endInset >= length) return shape.WithoutStroke();
            return shape.WithLinePoints(Move(first, start), Move(last, end));
        }
        // A path of several contours carries its markers on the first and the last one, which this does not shorten.
        if (!IsSingleOpenContour(shape.PathCommands)) return shape;
        List<OfficePathCommand> commands = ShortenEnd(Reverse(ShortenEnd(shape.PathCommands, endInset, endOutward)), startInset, startOutward);
        if (commands.Count < 2) return shape.WithoutStroke();
        commands = Reverse(commands);
        OfficeShape line = shape.WithPathCommands(commands);
        if (shape.FillColor.HasValue || shape.FillGradient != null || shape.FillRadialGradient != null) {
            fill = shape.WithoutStroke();
            fill.StrokeStartMarker = fill.StrokeEndMarker = null;
            fill.Shadow = null;
            fill.Glow = null;
            line.FillColor = null;
            line.FillGradient = null;
            line.FillRadialGradient = null;
        }
        return line;

        static List<OfficePathCommand> ShortenEnd(IReadOnlyList<OfficePathCommand> path, double inset, OfficePoint outward) {
            var kept = path.ToList();
            if (!(inset > 0D) || kept.Count < 2) return kept;
            int piece = FindEntry(kept, inset, out OfficePoint entry);
            kept.RemoveRange(piece + 1, kept.Count - piece - 1);
            if (piece == 0) return kept;
            kept[piece] = kept[piece].Kind == OfficePathCommandKind.LineTo ? OfficePathCommand.LineTo(entry)
                : piece < path.Count - 1 ? kept[piece] : MoveEnd(ToCubic(kept[piece - 1].Point, kept[piece]), Inward(outward, inset));
            return kept;
        }
        static OfficePoint Inward(OfficePoint outward, double distance) {
            double length = Math.Sqrt(outward.X * outward.X + outward.Y * outward.Y);
            return length > 0D && distance > 0D ? new OfficePoint(-outward.X / length * distance, -outward.Y / length * distance) : default;
        }
        static OfficePoint Move(OfficePoint point, OfficePoint offset) => new OfficePoint(point.X + offset.X, point.Y + offset.Y);
        // Both ends of a quadratic curve share one control point, which cannot move with one of them alone.
        static OfficePathCommand ToCubic(OfficePoint from, OfficePathCommand command) => command.Kind != OfficePathCommandKind.QuadraticBezierTo ? command
            : OfficePathCommand.CubicBezierTo(TowardsControl(from, command.ControlPoint1), TowardsControl(command.Point, command.ControlPoint1), command.Point);
        static OfficePoint TowardsControl(OfficePoint point, OfficePoint control) =>
            new OfficePoint(point.X + (control.X - point.X) * 2D / 3D, point.Y + (control.Y - point.Y) * 2D / 3D);
        static OfficePathCommand MoveEnd(OfficePathCommand curve, OfficePoint offset) =>
            OfficePathCommand.CubicBezierTo(curve.ControlPoint1, Move(curve.ControlPoint2, offset), Move(curve.Point, offset));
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
        tip = new OfficePoint(tip.X + (ux * marker.TipOffset), tip.Y + (uy * marker.TipOffset));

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
                double notch = marker.NotchLength ?? markerLength * 0.62D;
                OfficePoint inset = new OfficePoint(tip.X - (ux * notch), tip.Y - (uy * notch));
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
            tip = new OfficePoint(tip.X + (ux * marker.TipOffset), tip.Y + (uy * marker.TipOffset));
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
