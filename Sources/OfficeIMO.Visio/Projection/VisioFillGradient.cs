using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

/// <summary>Cached native gradient fill of a shape, resolved through its master without evaluating formulas.</summary>
internal sealed class VisioFillGradient {
    private readonly double _centerX = 0.5D, _centerY = 0.5D;

    private VisioFillGradient(int direction, double angle, IReadOnlyList<OfficeGradientStop> stops) {
        Direction = direction; Angle = angle; Stops = stops;
        (_centerX, _centerY) = direction switch {
            1 or 8 => (1D, 0D), 2 or 9 => (0D, 0D), 4 => (0.5D, 1D), 5 => (0.5D, 0D),
            6 or 11 => (1D, 1D), 7 or 12 => (0D, 1D), _ => (0.5D, 0.5D)
        };
    }

    // The center is a fraction of the shape's width and height from its bottom left corner.
    private VisioFillGradient(int direction, double centerX, double centerY, IReadOnlyList<OfficeGradientStop> stops) : this(direction, 0D, stops) {
        _centerX = centerX; _centerY = centerY;
    }

    /// <summary>FillGradientDir: 0 linear, 1-7 radial, 8-12 rectangular, 13 path.</summary>
    internal int Direction { get; }

    /// <summary>FillGradientAngle in radians, clockwise from left-to-right in page orientation.</summary>
    internal double Angle { get; }

    internal IReadOnlyList<OfficeGradientStop> Stops { get; }

    internal bool IsLinear => Direction == 0;

    internal bool IsRectangular => Direction >= 8 && Direction <= 12;

    /// <summary>Reads an enabled gradient. Returns false when the shape has none; <paramref name="unreadable"/> is set for an enabled gradient whose stops are not cached literals.</summary>
    internal static bool TryResolve(VisioShape shape, out VisioFillGradient? gradient, out bool unreadable) {
        gradient = null; unreadable = false;
        // Theme-driven values are outside the cached literal profile, like other theme formatting.
        if (!VisioShapeGeometry.TryParseLiteralWithoutShape(Cell(shape, "FillGradientEnabled"), out double flag) || flag == 0)
            return (gradient = FromPattern(shape)) != null;
        int direction = VisioShapeGeometry.TryParseLiteralWithoutShape(Cell(shape, "FillGradientDir"), out double rawDirection)
            && rawDirection >= 0 && rawDirection <= 13 ? (int)rawDirection : 0;
        double angle = VisioShapeGeometry.TryParseLiteralWithoutShape(Cell(shape, "FillGradientAngle"), out double rawAngle)
            && !double.IsNaN(rawAngle) && !double.IsInfinity(rawAngle) ? rawAngle : Math.PI / 2D;
        var stops = new List<OfficeGradientStop>();
        SortedDictionary<int, List<XElement>> rows = Rows(shape);
        if (rows.Count > 0) {
            // Visio's base style has a white stop at the start; files leave out what matches it.
            if (!rows.ContainsKey(0)) rows.Add(0, new List<XElement>());
            double previous = 0D;
            foreach (List<XElement> row in rows.Values) {
                if (row.Count > 0 && (string?)row[0].Attribute("Del") == "1") continue;
                string color = RowCell(row, "GradientStopColor") ?? "1";
                if (!VisioHelpers.TryResolveColor(color, shape.OwnerPage?.OwnerDocument, out OfficeColor parsed)) { unreadable = true; return false; }
                double position = VisioShapeGeometry.TryParseLiteralWithoutShape(RowCell(row, "GradientStopPosition"), out double rawPosition)
                    ? rawPosition : stops.Count == 0 ? 0D : 1D;
                position = Math.Max(previous, Math.Min(1D, Math.Max(0D, position)));
                if (VisioShapeGeometry.TryParseLiteralWithoutShape(RowCell(row, "GradientStopColorTrans"), out double transparency)
                    && transparency > 0 && transparency <= 1)
                    parsed = OfficeColor.FromRgba(parsed.R, parsed.G, parsed.B, (byte)Math.Round(parsed.A * (1D - transparency)));
                stops.Add(new OfficeGradientStop(position, parsed));
                previous = position;
            }
        }
        if (rows.Count == 0 && (gradient = FromPattern(shape)) != null) return true;
        if (stops.Count < 2) { unreadable = true; return false; }
        // Visio pads before the first and after the last stop; the shared model spans the full 0..1 range.
        if (stops[0].Offset > 0D) stops.Insert(0, new OfficeGradientStop(0D, stops[0].Color));
        if (stops[stops.Count - 1].Offset < 1D) stops.Add(new OfficeGradientStop(1D, stops[stops.Count - 1].Color));
        gradient = new VisioFillGradient(direction, angle, stops);
        return true;
    }

    /// <summary>
    /// Fill patterns 25 to 40 are gradients between the foreground and background colors: 25-30 linear, 31-34 rectangular
    /// and 36-39 radial from the corners, 35 and 40 from the middle.
    /// </summary>
    private static VisioFillGradient? FromPattern(VisioShape shape) {
        int pattern = shape.FillPattern;
        if (pattern < 25 || pattern > 40 || !VisioHelpers.TryResolveColor(Cell(shape, "FillBkgnd") ?? Styled(shape, "FillBkgnd") ?? "0", shape.OwnerPage?.OwnerDocument, out OfficeColor back)) return null;
        if (VisioShapeGeometry.TryParseLiteralWithoutShape(Cell(shape, "FillBkgndTrans") ?? Styled(shape, "FillBkgndTrans"), out double transparency) && transparency > 0 && transparency <= 1)
            back = OfficeColor.FromRgba(back.R, back.G, back.B, (byte)Math.Round(back.A * (1D - transparency)));
        OfficeColor front = shape.FillColor;
        OfficeGradientStop[] stops = pattern is 26 or 29
            ? new[] { new OfficeGradientStop(0D, back), new OfficeGradientStop(0.5D, front), new OfficeGradientStop(1D, back) }
            : new[] { new OfficeGradientStop(0D, front), new OfficeGradientStop(1D, back) };
        if (pattern <= 30) return new VisioFillGradient(0, pattern switch { 27 => Math.PI, 28 or 29 => Math.PI / 2D, 30 => Math.PI * 1.5D, _ => 0D }, stops);
        int direction = pattern <= 35 ? 8 : 1, corner = (pattern - 31) % 5;
        return corner == 4 ? new VisioFillGradient(direction, 0.5D, 0.5D, stops)
            : new VisioFillGradient(direction, corner % 2, corner < 2 ? 1D : 0D, stops);
    }

    /// <summary>
    /// Places the gradient in a renderer's coordinates. <paramref name="map"/> takes local shape inches.
    /// A linear gradient yields its start and end points; FillGradientAngle follows the Office convention,
    /// clockwise from left-to-right as displayed, and the line spans the frame's projected extent. Other
    /// directions yield a frame whose unit square maps the gradient circle (centre 0.5, radius 0.5) onto an
    /// ellipse around the gradient's center that reaches the farthest corners of the shape's local frame, or
    /// onto the rectangle that reaches its farthest edges.
    /// </summary>
    internal bool TryPlace(VisioShape shape, Func<double, double, OfficePoint> map,
        out OfficePoint start, out OfficePoint end, out OfficeTransform radialFrame) {
        double width = shape.WidthInches, height = shape.HeightInches;
        start = end = default; radialFrame = OfficeTransform.Identity;
        if (IsLinear) {
            double dx = Math.Cos(Angle), dy = -Math.Sin(Angle);
            double half = (Math.Abs(width * dx) + Math.Abs(height * dy)) / 2D;
            start = map(width / 2D - dx * half, height / 2D - dy * half);
            end = map(width / 2D + dx * half, height / 2D + dy * half);
            return start.X != end.X || start.Y != end.Y;
        }
        double reachX = Math.Max(_centerX, 1D - _centerX), reachY = Math.Max(_centerY, 1D - _centerY);
        double reach = IsRectangular ? Math.Max(reachX, reachY) : Math.Sqrt(reachX * reachX + reachY * reachY);
        OfficePoint origin = map((_centerX - reach) * width, (_centerY + reach) * height);
        OfficePoint unitX = map((_centerX + reach) * width, (_centerY + reach) * height);
        OfficePoint unitY = map((_centerX - reach) * width, (_centerY - reach) * height);
        radialFrame = new OfficeTransform(unitX.X - origin.X, unitX.Y - origin.Y, unitY.X - origin.X, unitY.Y - origin.Y, origin.X, origin.Y);
        return radialFrame.TryInvert(out _);
    }

    /// <summary>Creates a per-pixel color function for raster fills in the same coordinates as <paramref name="map"/>.</summary>
    internal Func<double, double, OfficeColor>? CreatePaint(VisioShape shape, Func<double, double, OfficePoint> map) {
        if (!TryPlace(shape, map, out OfficePoint start, out OfficePoint end, out OfficeTransform frame)) return null;
        IReadOnlyList<OfficeGradientStop> stops = Stops;
        if (IsLinear) {
            double dx = end.X - start.X, dy = end.Y - start.Y, length = dx * dx + dy * dy;
            return (x, y) => OfficeRasterCanvas.InterpolateGradientStops(stops, Clamp(((x - start.X) * dx + (y - start.Y) * dy) / length));
        }
        OfficeTransform inverse = frame.Invert();
        return (x, y) => {
            OfficePoint unit = inverse.TransformPoint(new OfficePoint(x, y));
            double ux = unit.X - 0.5D, uy = unit.Y - 0.5D;
            double distance = IsRectangular ? Math.Max(Math.Abs(ux), Math.Abs(uy)) : Math.Sqrt(ux * ux + uy * uy);
            return OfficeRasterCanvas.InterpolateGradientStops(stops, Clamp(distance / 0.5D));
        };
    }

    /// <summary>
    /// A rectangular gradient as two linear ones that meet on the diagonals of <paramref name="frame"/>: one across it and one
    /// down it, each with the two regions it paints. The regions grow until they hold the <paramref name="outline"/>, where the
    /// last color continues outside the frame.
    /// </summary>
    internal IReadOnlyList<RectangularSide> Sides(OfficeTransform frame, IEnumerable<OfficePoint> outline) {
        OfficeTransform inverse = frame.Invert();
        double reach = 0.5D;
        foreach (OfficePoint point in outline) {
            OfficePoint unit = inverse.TransformPoint(point);
            reach = Math.Max(reach, Math.Max(Math.Abs(unit.X - 0.5D), Math.Abs(unit.Y - 0.5D)) * 1.001D);
        }
        double near = 0.5D - reach, far = 0.5D + reach;
        var stops = new List<OfficeGradientStop>(Stops.Count * 2);
        for (int index = Stops.Count - 1; index >= 0; index--) stops.Add(new OfficeGradientStop((1D - Stops[index].Offset) / 2D, Stops[index].Color));
        foreach (OfficeGradientStop stop in Stops) stops.Add(new OfficeGradientStop((1D + stop.Offset) / 2D, stop.Color));
        OfficePoint At(double x, double y) => frame.TransformPoint(new OfficePoint(x, y));
        OfficePoint middle = At(0.5D, 0.5D), topLeft = At(near, near), topRight = At(far, near), bottomLeft = At(near, far), bottomRight = At(far, far);
        return new[] {
            new RectangularSide(At(0D, 0.5D), At(1D, 0.5D), stops, new[] { new[] { middle, bottomLeft, topLeft }, new[] { middle, topRight, bottomRight } }),
            new RectangularSide(At(0.5D, 0D), At(0.5D, 1D), stops, new[] { new[] { middle, topLeft, topRight }, new[] { middle, bottomRight, bottomLeft } })
        };
    }

    internal sealed class RectangularSide {
        internal RectangularSide(OfficePoint start, OfficePoint end, IReadOnlyList<OfficeGradientStop> stops, OfficePoint[][] regions) {
            Start = start; End = end; Stops = stops; Regions = regions;
        }

        internal OfficePoint Start { get; }

        internal OfficePoint End { get; }

        internal IReadOnlyList<OfficeGradientStop> Stops { get; }

        internal OfficePoint[][] Regions { get; }
    }

    private static double Clamp(double value) => double.IsNaN(value) ? 0D : Math.Max(0D, Math.Min(1D, value));

    private static IEnumerable<VisioShape> Chain(VisioShape shape) {
        VisioShape? current = shape;
        for (int depth = 0; current != null && depth < 8; depth++) {
            yield return current;
            VisioShape? next = current.MasterShape ?? current.Master?.Shape;
            current = ReferenceEquals(next, current) ? null : next;
        }
    }

    internal static string? Cell(VisioShape shape, string name) {
        foreach (VisioShape source in Chain(shape))
            foreach (XElement cell in source.PreservedCellElements)
                if ((string?)cell.Attribute("N") == name) return (string?)cell.Attribute("V");
        return null;
    }

    private static string? Styled(VisioShape shape, string name) => shape.ThemeCells != null && shape.ThemeCells.TryGetValue(name, out string? value) ? value : null;

    // Rows by number, each with the shape's own cells before those of its masters.
    private static SortedDictionary<int, List<XElement>> Rows(VisioShape shape) {
        var rows = new SortedDictionary<int, List<XElement>>();
        foreach (VisioShape source in Chain(shape))
            foreach (XElement section in source.PreservedNonGeometrySections.Where(section => (string?)section.Attribute("N") == "FillGradient")) {
                // A deleted section leaves out the stops of the masters as well.
                if ((string?)section.Attribute("Del") is "1" or "true") return rows;
                int position = 0;
                foreach (XElement row in section.Elements(section.Name.Namespace + "Row")) {
                    int index = int.TryParse((string?)row.Attribute("IX"), NumberStyles.None, CultureInfo.InvariantCulture, out int number) ? number : position;
                    if (!rows.TryGetValue(index, out List<XElement>? sources)) rows.Add(index, sources = new List<XElement>());
                    sources.Add(row);
                    position++;
                }
            }
        return rows;
    }

    private static string? RowCell(List<XElement> rows, string name) => rows.SelectMany(row => row.Elements(row.Name.Namespace + "Cell"))
        .FirstOrDefault(cell => (string?)cell.Attribute("N") == name)?.Attribute("V")?.Value;

    internal static string Describe(int direction) => direction switch {
        0 => "linear",
        <= 7 => "radial",
        <= 12 => "rectangular",
        _ => "path"
    } + " (" + direction.ToString(CultureInfo.InvariantCulture) + ")";
}
