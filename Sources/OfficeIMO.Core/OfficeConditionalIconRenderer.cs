using System.Text;

namespace OfficeIMO.Drawing;

/// <summary>
/// Draws the icons of conditional formats. Every icon is a list of simple parts on a square of 24 units, so that SVG, raster
/// and PDF output show the same picture.
/// </summary>
internal static partial class OfficeConditionalIconRenderer {
    private const double Grid = 24D;

    /// <summary>
    /// Draws a conditional-formatting icon on a raster canvas.
    /// </summary>
    public static void DrawRaster(OfficeRasterCanvas canvas, double x, double y, double size, OfficeConditionalIcon icon) {
        ArgumentNullException.ThrowIfNull(canvas);
        if (size <= 0D || icon.Kind == OfficeConditionalIconKind.None) return;

        double unit = size / Grid;
        foreach (Part part in CreateParts(icon)) {
            double strokeWidth = Math.Max(1D, part.StrokeWidth * unit);
            IReadOnlyList<OfficePoint> points = part.Curve != null
                ? OfficePathFlattener.Flatten(OfficeGeometry.CreateCircularSectorPathCommands(x + part.Curve.Value.X * unit, y + part.Curve.Value.Y * unit,
                    part.Radius * unit, 0D, -Math.PI / 2D, part.Sweep), 0D, 0D, 1D)[0].Points
                : part.Points.Select(point => new OfficePoint(x + point.X * unit, y + point.Y * unit)).ToArray();
            if (part.IsCircle) {
                double left = x + (part.Points[0].X - part.Radius) * unit, top = y + (part.Points[0].Y - part.Radius) * unit, width = part.Radius * 2D * unit;
                if (part.Fill is { } disc) canvas.FillEllipse(left, top, width, width, disc);
                if (part.Stroke is { } ring) canvas.DrawEllipse(left, top, width, width, ring, strokeWidth);
                continue;
            }
            if (part.Fill is { } fill) canvas.FillPolygon(points, fill);
            if (part.Stroke is not { } stroke) continue;
            if (part.IsOpen) canvas.DrawPolyline(points, stroke, strokeWidth);
            else canvas.DrawPolygon(points, stroke, strokeWidth);
        }
    }

    /// <summary>
    /// Appends SVG markup for a conditional-formatting icon.
    /// </summary>
    public static StringBuilder AppendSvg(StringBuilder builder, double x, double y, double size, OfficeConditionalIcon icon) {
        ArgumentNullException.ThrowIfNull(builder);
        if (size <= 0D || icon.Kind == OfficeConditionalIconKind.None) return builder;

        double unit = size / Grid;
        foreach (Part part in CreateParts(icon)) {
            var paint = new StringBuilder();
            if (part.Fill is { } fill) paint.AppendPaintAttribute("fill", fill);
            else paint.AppendAttribute("fill", "none");
            if (part.Stroke is { } stroke) {
                paint.AppendPaintAttribute("stroke", stroke).AppendNumberAttribute("stroke-width", part.StrokeWidth * unit);
                if (part.IsOpen) paint.AppendAttribute("stroke-linecap", "round").AppendAttribute("stroke-linejoin", "round");
            }
            string attributes = paint.ToString();
            if (part.Curve is { } centre) {
                builder.AppendPathElement(OfficeGeometry.CreateCircularSectorPathCommands(x + centre.X * unit, y + centre.Y * unit,
                    part.Radius * unit, 0D, -Math.PI / 2D, part.Sweep), attributes: attributes);
                continue;
            }
            OfficePoint[] points = part.Points.Select(point => new OfficePoint(x + point.X * unit, y + point.Y * unit)).ToArray();
            if (part.IsCircle) builder.AppendCircleElement(points[0].X, points[0].Y, part.Radius * unit, attributes);
            else if (part.IsOpen) builder.AppendPolylineElement(points, attributes);
            else builder.AppendPolygonElement(points, attributes);
        }
        return builder;
    }

    /// <summary>A filled or outlined piece of an icon: a polygon, an open line, a disc or a sector of one.</summary>
    private sealed class Part {
        internal OfficePoint[] Points { get; private set; } = Array.Empty<OfficePoint>();
        internal OfficePoint? Curve { get; private set; }
        internal double Radius { get; private set; }
        internal double Sweep { get; private set; }
        internal bool IsOpen { get; private set; }
        internal bool IsCircle => Radius > 0D && Curve == null;
        internal OfficeColor? Fill { get; private set; }
        internal OfficeColor? Stroke { get; private set; }
        internal double StrokeWidth { get; private set; }

        internal static Part Polygon(OfficeColor? fill, OfficeColor? stroke, params double[] coordinates) =>
            new() { Points = ToPoints(coordinates), Fill = fill, Stroke = stroke, StrokeWidth = 1D };

        internal static Part Box(OfficeColor fill, OfficeColor? stroke, double left, double top, double right, double bottom) =>
            Polygon(fill, stroke, left, top, right, top, right, bottom, left, bottom);

        internal static Part Line(OfficeColor stroke, double width, params double[] coordinates) =>
            new() { Points = ToPoints(coordinates), Stroke = stroke, StrokeWidth = width, IsOpen = true };

        internal static Part Circle(OfficeColor fill, OfficeColor? stroke, double x, double y, double radius) =>
            new() { Points = new[] { new OfficePoint(x, y) }, Radius = radius, Fill = fill, Stroke = stroke, StrokeWidth = 1D };

        internal static Part Sector(OfficeColor fill, double x, double y, double radius, double sweep) =>
            new() { Curve = new OfficePoint(x, y), Radius = radius, Sweep = sweep, Fill = fill };

        private static OfficePoint[] ToPoints(double[] coordinates) {
            var points = new OfficePoint[coordinates.Length / 2];
            for (int index = 0; index < points.Length; index++) points[index] = new OfficePoint(coordinates[index * 2], coordinates[index * 2 + 1]);
            return points;
        }
    }

    private static IEnumerable<Part> CreateParts(OfficeConditionalIcon icon) {
        (OfficeColor fill, OfficeColor edge) = GetColors(icon.Color);
        switch (icon.Shape) {
            case OfficeConditionalIconShape.Circle:
                return new[] { Part.Circle(fill, edge, 12, 12, 10.5) };
            case OfficeConditionalIconShape.RimmedCircle:
                return new[] {
                    Part.Polygon(Charcoal, CharcoalEdge, 3, 1.5, 21, 1.5, 22.5, 3, 22.5, 21, 21, 22.5, 3, 22.5, 1.5, 21, 1.5, 3),
                    Part.Circle(fill, null, 12, 12, 7)
                };
            case OfficeConditionalIconShape.Diamond:
                return new[] { Part.Polygon(fill, edge, 12, 1.2, 22.5, 12, 12, 22.8, 1.5, 12) };
            case OfficeConditionalIconShape.Triangle:
                return new[] { Part.Polygon(fill, edge, 12, 2, 22.1, 20.5, 1.9, 20.5) };
            case OfficeConditionalIconShape.CircledCheck:
                return new[] { Part.Circle(fill, edge, 12, 12, 10.5), Part.Line(OfficeColor.White, 2.8, 6.4, 13.2, 9.4, 16, 16.8, 7.8) };
            case OfficeConditionalIconShape.CircledExclamation:
                return new[] { Part.Circle(fill, edge, 12, 12, 10.5), Part.Box(OfficeColor.White, null, 10.8, 4, 13.2, 15), Part.Circle(OfficeColor.White, null, 12, 18.7, 1.4) };
            case OfficeConditionalIconShape.CircledCross:
                return new[] { Part.Circle(fill, edge, 12, 12, 10.5), Part.Line(OfficeColor.White, 2.8, 7.4, 7.4, 16.6, 16.6), Part.Line(OfficeColor.White, 2.8, 16.6, 7.4, 7.4, 16.6) };
            case OfficeConditionalIconShape.Check:
                return new[] { Part.Polygon(fill, edge, 1.6, 12.2, 4.4, 9.3, 9, 14.6, 19, 1.8, 22.4, 4.8, 9.4, 21.8) };
            case OfficeConditionalIconShape.Exclamation:
                return new[] { Part.Polygon(fill, edge, 8.9, 1.5, 15.1, 1.5, 14.2, 17.2, 9.8, 17.2), Part.Circle(fill, edge, 12, 20.2, 2.6) };
            case OfficeConditionalIconShape.Cross:
                return new[] { Part.Polygon(fill, edge, 4.8, 1.5, 12, 8.7, 19.2, 1.5, 22.5, 4.8, 15.3, 12, 22.5, 19.2, 19.2, 22.5, 12, 15.3, 4.8, 22.5, 1.5, 19.2, 8.7, 12, 1.5, 4.8) };
            case OfficeConditionalIconShape.UpArrow:
                return new[] { Part.Polygon(fill, edge, UpArrow) };
            case OfficeConditionalIconShape.DownArrow:
                return new[] { Part.Polygon(fill, edge, Map(UpArrow, static (x, y) => (x, 24 - y))) };
            case OfficeConditionalIconShape.SideArrow:
                return new[] { Part.Polygon(fill, edge, Map(UpArrow, static (x, y) => (24 - y, x))) };
            case OfficeConditionalIconShape.RisingArrow:
                return new[] { Part.Polygon(fill, edge, RisingArrow) };
            case OfficeConditionalIconShape.FallingArrow:
                return new[] { Part.Polygon(fill, edge, Map(RisingArrow, static (x, y) => (x, 24 - y))) };
            case OfficeConditionalIconShape.Flag:
                return new[] { Part.Box(LightGrayEdge, null, 5, 1, 7, 23), Part.Polygon(fill, edge, 8.5, 1.8, 20.4, 7.5, 8.5, 13.2) };
            case OfficeConditionalIconShape.Bars:
                return Enumerable.Range(0, 4).Select(index => {
                    (OfficeColor bar, OfficeColor outline) = index < icon.Level ? (Blue, BlueEdge) : (LightGrayFill, LightGrayEdge);
                    return Part.Box(bar, outline, 1.5 + index * 5, 13.5 - index * 4, 6.5 + index * 5, 22.5);
                });
            case OfficeConditionalIconShape.Boxes:
                return BoxOrigins.Select((origin, index) => {
                    (OfficeColor box, OfficeColor outline) = index < icon.Level ? (Blue, BlueEdge) : (LightGrayFill, LightGrayEdge);
                    return Part.Box(box, outline, origin.X, origin.Y, origin.X + 11, origin.Y + 11);
                });
            case OfficeConditionalIconShape.Quarters:
                if (icon.Level >= 4) return new[] { Part.Circle(Charcoal, CharcoalEdge, 12, 12, 10.5) };
                return icon.Level == 0
                    ? new[] { Part.Circle(OfficeColor.White, Charcoal, 12, 12, 10.5) }
                    : new[] { Part.Circle(OfficeColor.White, Charcoal, 12, 12, 10.5), Part.Sector(Charcoal, 12, 12, 10.5, Math.PI / 2D * icon.Level) };
            case OfficeConditionalIconShape.Star: {
                (OfficeColor gold, OfficeColor goldEdge) = GetColors(OfficeConditionalIconColor.Gold);
                if (icon.Level >= 2) return new[] { Part.Polygon(gold, goldEdge, Star) };
                Part empty = Part.Polygon(OfficeColor.White, LightGrayEdge, Star);
                // The left half runs from the lower to the upper point on the axis.
                double[] half = Star.Skip(10).Concat(Star.Take(2)).ToArray();
                return icon.Level == 0 ? new[] { empty } : new[] { empty, Part.Polygon(gold, null, half), Part.Line(goldEdge, 1, half) };
            }
            case OfficeConditionalIconShape.SmallUpTriangle:
                return new[] { Part.Polygon(fill, edge, 12, 5.7, 22, 17.5, 2, 17.5) };
            case OfficeConditionalIconShape.SmallDownTriangle:
                return new[] { Part.Polygon(fill, edge, 2, 6.5, 22, 6.5, 12, 18.3) };
            case OfficeConditionalIconShape.Dash:
                return new[] { Part.Box(fill, edge, 1.5, 8.5, 22.5, 15.5) };
            default:
                throw new ArgumentOutOfRangeException(nameof(icon));
        }
    }

    private static readonly double[] UpArrow = { 12, 1.7, 20.5, 9.4, 20.5, 15.8, 14.5, 10.8, 14.5, 22.5, 9.5, 22.5, 9.5, 10.8, 3.5, 15.8, 3.5, 9.4 };

    private static readonly double[] RisingArrow = { 7.8, 3.5, 20.5, 3.5, 20.5, 16.2, 16.5, 19.8, 16.5, 11.3, 7.2, 20.6, 3.4, 16.8, 12.7, 7.5, 4.2, 7.5 };

    // Clockwise from the upper point; the sixth point is the lower one on the axis.
    private static readonly double[] Star = { 12, 1.5, 14.8, 9.8, 22.4, 9.8, 16.4, 14.8, 18.8, 22.4, 12, 17.8, 5.2, 22.4, 7.6, 14.8, 1.6, 9.8, 9.2, 9.8 };

    // In the order in which Excel fills them.
    private static readonly (double X, double Y)[] BoxOrigins = { (0.5, 12.5), (11.5, 12.5), (0.5, 1.5), (11.5, 1.5) };

    private static double[] Map(double[] coordinates, Func<double, double, (double X, double Y)> map) {
        var mapped = new double[coordinates.Length];
        for (int index = 0; index < coordinates.Length; index += 2) (mapped[index], mapped[index + 1]) = map(coordinates[index], coordinates[index + 1]);
        return mapped;
    }

    private static readonly OfficeColor Blue = OfficeColor.FromRgb(74, 125, 177), BlueEdge = OfficeColor.FromRgb(51, 95, 140);
    private static readonly OfficeColor LightGrayFill = OfficeColor.FromRgb(179, 179, 179), LightGrayEdge = OfficeColor.FromRgb(114, 114, 114);
    private static readonly OfficeColor Charcoal = OfficeColor.FromRgb(80, 80, 80), CharcoalEdge = OfficeColor.FromRgb(48, 48, 48);

    // The colors of the icons in Excel, read from its PDF export. No icon of Excel is light green or orange; those lie between the others.
    private static (OfficeColor Fill, OfficeColor Edge) GetColors(OfficeConditionalIconColor color) => color switch {
        OfficeConditionalIconColor.Gold => (OfficeColor.FromRgb(234, 194, 130), OfficeColor.FromRgb(164, 128, 43)),
        OfficeConditionalIconColor.Green => (OfficeColor.FromRgb(104, 164, 144), OfficeColor.FromRgb(50, 111, 91)),
        OfficeConditionalIconColor.Gray => (OfficeColor.FromRgb(128, 128, 128), OfficeColor.FromRgb(100, 98, 98)),
        OfficeConditionalIconColor.Charcoal => (Charcoal, CharcoalEdge),
        OfficeConditionalIconColor.LightGray => (OfficeColor.FromRgb(177, 177, 177), LightGrayEdge),
        OfficeConditionalIconColor.Pink => (OfficeColor.FromRgb(237, 178, 163), OfficeColor.FromRgb(176, 130, 117)),
        OfficeConditionalIconColor.LightRed => (OfficeColor.FromRgb(216, 99, 68), OfficeColor.FromRgb(158, 56, 28)),
        OfficeConditionalIconColor.LightGreen => (OfficeColor.FromRgb(159, 190, 130), OfficeColor.FromRgb(125, 155, 97)),
        OfficeConditionalIconColor.Orange => (OfficeColor.FromRgb(226, 140, 82), OfficeColor.FromRgb(170, 97, 43)),
        _ => (OfficeColor.FromRgb(214, 85, 50), OfficeColor.FromRgb(158, 56, 28))
    };
}
