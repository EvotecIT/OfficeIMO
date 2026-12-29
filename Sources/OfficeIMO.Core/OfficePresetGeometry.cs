namespace OfficeIMO.Drawing;

/// <summary>How the fill of a part differs from the fill of its preset shape.</summary>
internal enum OfficePresetPartFill { Normal, None, Light, Lighter, Dark, Darker }

/// <summary>A part of a preset shape with its own fill tone, which may leave out the outline.</summary>
internal readonly struct OfficePresetPart {
    internal OfficePresetPart(OfficeShape shape, OfficePresetPartFill fill, bool stroked) { Shape = shape; Fill = fill; Stroked = stroked; }
    internal OfficeShape Shape { get; }
    internal OfficePresetPartFill Fill { get; }
    internal bool Stroked { get; }

    private bool IsLight => Fill is OfficePresetPartFill.Light or OfficePresetPartFill.Lighter;
    private double Share => Fill switch { OfficePresetPartFill.Light or OfficePresetPartFill.Dark => 0.2D, OfficePresetPartFill.Lighter or OfficePresetPartFill.Darker => 0.4D, _ => 0D };

    /// <summary>The transparent white or black that gives any fill the tone of the part when it lies over it.</summary>
    internal OfficeColor Veil => IsLight ? OfficeColor.FromRgba(255, 255, 255, (byte)Math.Round(Share * 255D)) : OfficeColor.FromRgba(0, 0, 0, (byte)Math.Round(Share * 255D));

    /// <summary>The fill colour of the part, given the one of the shape.</summary>
    internal OfficeColor Tone(OfficeColor color) {
        double share = Share;
        int target = IsLight ? 255 : 0;
        byte Mix(byte value) => (byte)Math.Round(value + (target - value) * share);
        return share == 0D ? color : OfficeColor.FromRgba(Mix(color.R), Mix(color.G), Mix(color.B), color.A);
    }
}

/// <summary>A preset shape in its frame: one outline, the parts drawn one after the other, and where its text goes.</summary>
internal sealed class OfficePresetGeometry {
    internal OfficePresetGeometry(OfficeShape line) : this(line, new[] { new OfficePresetPart(line, OfficePresetPartFill.None, true) }, (0D, 0D, line.Width, line.Height)) { }

    internal OfficePresetGeometry(OfficeShape outline, IReadOnlyList<OfficePresetPart> parts, (double X, double Y, double Width, double Height) textArea) {
        Outline = outline;
        Parts = parts;
        TextArea = textArea;
    }

    internal OfficeShape Outline { get; }
    internal IReadOnlyList<OfficePresetPart> Parts { get; }
    /// <summary>The text area, mirrored with the shape.</summary>
    internal (double X, double Y, double Width, double Height) TextArea { get; }
    /// <summary>Whether <see cref="Outline"/> with one fill and one line draws the shape.</summary>
    internal bool IsPlain => Parts.Count == 1 && Parts[0].Fill == OfficePresetPartFill.Normal && Parts[0].Stroked;
}

/// <summary>Draws the parts of a preset in the shape's own size and mirrors and stretches them into the frame.</summary>
internal sealed class OfficePresetPen {
    private readonly double _scaleX, _scaleY;
    private readonly bool _flipX, _flipY;
    private readonly IReadOnlyDictionary<string, long> _adjustments;
    private readonly List<(List<OfficePathCommand> Commands, OfficePresetPartFill Fill, bool Stroked)> _parts = new();
    private List<OfficePathCommand>? _current;
    private readonly SortedDictionary<string, long>? _defaults;
    private OfficeShape? _simple;
    private double _x, _y, _left, _top, _right, _bottom;

    internal OfficePresetPen(double width, double height, double scaleX, double scaleY, bool flipX, bool flipY, IReadOnlyDictionary<string, long> adjustments,
        SortedDictionary<string, long>? defaults = null) {
        _defaults = defaults;
        FrameWidth = width; FrameHeight = height;
        _scaleX = scaleX; _scaleY = scaleY; _flipX = flipX; _flipY = flipY; _adjustments = adjustments;
        W = width / scaleX; H = height / scaleY; Side = Math.Min(W, H);
        _right = W; _bottom = H;
    }

    private double FrameWidth { get; }
    private double FrameHeight { get; }
    internal double W { get; }
    internal double H { get; }
    /// <summary>The shorter side, which most adjustments are a share of.</summary>
    internal double Side { get; }

    /// <summary>An adjustment as a share, or its default, kept in range.</summary>
    internal double Share(string name, double fallback, double maximum = double.MaxValue, double minimum = 0D) =>
        Math.Max(minimum, Math.Min(maximum, Read(name, fallback, 100000D)));

    /// <summary>An angle adjustment in degrees, clockwise from the right.</summary>
    internal double Angle(string name, double fallback) => Read(name, fallback, 60000D);

    private double Read(string name, double fallback, double units) {
        if (_defaults != null) _defaults[name] = (long)Math.Round(fallback * units);
        return _adjustments.TryGetValue(name, out long value) ? value / units : fallback;
    }

    internal OfficePresetPen Part(OfficePresetPartFill fill = OfficePresetPartFill.Normal, bool stroked = true) {
        _parts.Add((_current = new List<OfficePathCommand>(), fill, stroked));
        return this;
    }

    private List<OfficePathCommand> Current => _current ?? Part()._current!;
    private OfficePoint At(double x, double y) => new(Snap((_flipX ? W - x : x) * _scaleX, FrameWidth), Snap((_flipY ? H - y : y) * _scaleY, FrameHeight));

    /// <summary>Puts a point that misses the edge of the frame only by rounding on it.</summary>
    private static double Snap(double value, double size) =>
        Math.Abs(value) <= size * 1e-9D ? 0D : Math.Abs(value - size) <= size * 1e-9D ? size : value;

    internal OfficePresetPen Move(double x, double y) { Current.Add(OfficePathCommand.MoveTo(At(_x = x, _y = y))); return this; }
    internal OfficePresetPen Line(double x, double y) { Current.Add(OfficePathCommand.LineTo(At(_x = x, _y = y))); return this; }
    internal OfficePresetPen Curve(double x1, double y1, double x2, double y2, double x, double y) {
        Current.Add(OfficePathCommand.CubicBezierTo(At(x1, y1), At(x2, y2), At(_x = x, _y = y)));
        return this;
    }
    internal OfficePresetPen Close() { Current.Add(OfficePathCommand.Close()); return this; }

    /// <summary>An elliptical arc from the current point. The angles run clockwise from the right on the circle the ellipse is stretched from.</summary>
    internal OfficePresetPen Arc(double radiusX, double radiusY, double start, double sweep) {
        if (radiusX <= 0D || radiusY <= 0D) return this;
        foreach (OfficePathCommand c in OfficeGeometry.CreateEllipticalArcCubicBezierCommands(new OfficePoint(_x, _y), radiusX, radiusY, start * Math.PI / 180D, sweep * Math.PI / 180D))
            Curve(c.ControlPoint1.X, c.ControlPoint1.Y, c.ControlPoint2.X, c.ControlPoint2.Y, c.Point.X, c.Point.Y);
        return this;
    }

    internal OfficePresetPen Polygon(params (double X, double Y)[] points) {
        for (int i = 0; i < points.Length; i++) if (i == 0) Move(points[i].X, points[i].Y); else Line(points[i].X, points[i].Y);
        return Close();
    }

    /// <summary>A polygon whose points are shares of the width and the height.</summary>
    internal OfficePresetPen Shares(params (double X, double Y)[] points) => Polygon(points.Select(point => (point.X * W, point.Y * H)).ToArray());

    internal OfficePresetPen Box(double left, double top, double right, double bottom, bool reverse = false) => reverse
        ? Polygon((left, top), (left, bottom), (right, bottom), (right, top))
        : Polygon((left, top), (right, top), (right, bottom), (left, bottom));

    internal OfficePresetPen Oval(double centerX, double centerY, double radiusX, double radiusY, bool reverse = false) =>
        Move(centerX + radiusX, centerY).Arc(radiusX, radiusY, 0D, reverse ? -360D : 360D).Close();

    /// <summary>The whole frame as a rectangle, rounded rectangle or ellipse, which other formats have a shape of their own for.</summary>
    internal OfficePresetPen Whole(OfficeShape shape) { _simple = shape; return this; }
    internal OfficePresetPen WholeBox() => Whole(OfficeShape.Rectangle(FrameWidth, FrameHeight)).Box(0D, 0D, W, H);
    /// <summary>A group that stretches one side more than the other makes the corners elliptical, which only a path can draw.</summary>
    internal OfficePresetPen WholeRounded(double radius) =>
        radius > 0D && Math.Abs(_scaleX - _scaleY) < 1e-6D ? Whole(OfficeShape.RoundedRectangle(FrameWidth, FrameHeight, Math.Min(radius * _scaleX, Math.Min(FrameWidth, FrameHeight) / 2D))) : this;
    internal OfficePresetPen WholeOval() => Whole(OfficeShape.Ellipse(FrameWidth, FrameHeight)).Oval(W / 2D, H / 2D, W / 2D, H / 2D);

    /// <summary>Where the text goes, in the shape's own size.</summary>
    internal bool Text(double left, double top, double right, double bottom) {
        _left = Math.Max(0D, Math.Min(left, right)); _right = Math.Min(W, Math.Max(left, right));
        _top = Math.Max(0D, Math.Min(top, bottom)); _bottom = Math.Min(H, Math.Max(top, bottom));
        return true;
    }
    internal bool TextShares(double left, double top, double right, double bottom) => Text(left * W, top * H, right * W, bottom * H);
    /// <summary>The rectangle in the ellipse that fills the frame.</summary>
    internal bool TextInOval() { const double inset = 0.14644660940672624D; return TextShares(inset, inset, 1D - inset, 1D - inset); }

    internal OfficePresetGeometry Finish() {
        OfficePoint first = At(_left, _top), second = At(_right, _bottom);
        var text = (Math.Min(first.X, second.X), Math.Min(first.Y, second.Y), Math.Abs(second.X - first.X), Math.Abs(second.Y - first.Y));
        var parts = new List<OfficePresetPart>(_parts.Count);
        foreach (var part in _parts) if (part.Commands.Count > 0)
            parts.Add(new OfficePresetPart(parts.Count == 0 && _simple != null ? _simple : ToShape(part.Commands), part.Fill, part.Stroked));
        if (parts.Count == 1) return new OfficePresetGeometry(parts[0].Shape, parts, text);
        // One path for all parts fills everything they cover: they turn the same way, and lines without a fill enclose nothing.
        OfficeShape outline = ToShape(_parts.SelectMany(part => part.Fill == OfficePresetPartFill.None ? WithoutArea(part.Commands)
            : SignedArea(part.Commands) < 0D ? Reverse(part.Commands) : part.Commands).ToList());
        outline.FillRule = OfficeFillRule.NonZero;
        return new OfficePresetGeometry(outline, parts, text);
    }

    private static IEnumerable<(OfficePoint Start, List<OfficePathCommand> Segments, bool Closed)> Figures(List<OfficePathCommand> commands) {
        for (int i = 0; i < commands.Count;) {
            OfficePoint start = commands[i++].Point;
            var segments = new List<OfficePathCommand>();
            while (i < commands.Count && commands[i].Kind is OfficePathCommandKind.LineTo or OfficePathCommandKind.CubicBezierTo) segments.Add(commands[i++]);
            bool closed = i < commands.Count && commands[i].Kind == OfficePathCommandKind.Close;
            if (closed) i++;
            yield return (start, segments, closed);
        }
    }

    private static IEnumerable<OfficePathCommand> Backwards(OfficePoint start, List<OfficePathCommand> segments) {
        for (int i = segments.Count - 1; i >= 0; i--) {
            OfficePoint to = i == 0 ? start : segments[i - 1].Point;
            OfficePathCommand segment = segments[i];
            yield return segment.Kind == OfficePathCommandKind.LineTo ? OfficePathCommand.LineTo(to)
                : OfficePathCommand.CubicBezierTo(segment.ControlPoint2, segment.ControlPoint1, to);
        }
    }

    private static List<OfficePathCommand> Reverse(List<OfficePathCommand> commands) {
        var result = new List<OfficePathCommand>(commands.Count);
        foreach (var figure in Figures(commands)) {
            result.Add(OfficePathCommand.MoveTo(figure.Segments.Count == 0 ? figure.Start : figure.Segments[figure.Segments.Count - 1].Point));
            result.AddRange(Backwards(figure.Start, figure.Segments));
            if (figure.Closed) result.Add(OfficePathCommand.Close());
        }
        return result;
    }

    /// <summary>
    /// Straight lines become one figure each, which keeps the ends that arrowheads are placed at. Curves run back on themselves.
    /// </summary>
    private static List<OfficePathCommand> WithoutArea(List<OfficePathCommand> commands) {
        var result = new List<OfficePathCommand>(commands.Count * 2);
        foreach (var figure in Figures(commands)) {
            if (figure.Closed) figure.Segments.Add(OfficePathCommand.LineTo(figure.Start));
            result.Add(OfficePathCommand.MoveTo(figure.Start));
            if (figure.Segments.TrueForAll(segment => segment.Kind == OfficePathCommandKind.LineTo)) {
                for (int i = 0; i < figure.Segments.Count; i++) {
                    if (i > 0) result.Add(OfficePathCommand.MoveTo(figure.Segments[i - 1].Point));
                    result.Add(figure.Segments[i]);
                }
                continue;
            }
            result.AddRange(figure.Segments);
            result.AddRange(Backwards(figure.Start, figure.Segments));
        }
        return result;
    }

    private static double SignedArea(List<OfficePathCommand> commands) {
        double area = 0D;
        foreach (var figure in Figures(commands)) {
            OfficePoint last = figure.Start;
            void Add(OfficePoint next) { area += last.X * next.Y - next.X * last.Y; last = next; }
            foreach (OfficePathCommand segment in figure.Segments) {
                if (segment.Kind == OfficePathCommandKind.CubicBezierTo) { Add(segment.ControlPoint1); Add(segment.ControlPoint2); }
                Add(segment.Point);
            }
            Add(figure.Start);
        }
        return area;
    }

    private OfficeShape ToShape(List<OfficePathCommand> commands) {
        double minX = double.MaxValue, minY = double.MaxValue, maxX = double.MinValue, maxY = double.MinValue;
        bool straight = commands.Count > 3;
        void Include(OfficePoint point) {
            minX = Math.Min(minX, point.X); maxX = Math.Max(maxX, point.X);
            minY = Math.Min(minY, point.Y); maxY = Math.Max(maxY, point.Y);
        }
        for (int i = 0; i < commands.Count; i++) {
            OfficePathCommand command = commands[i];
            straight &= command.Kind == (i == 0 ? OfficePathCommandKind.MoveTo : i == commands.Count - 1 ? OfficePathCommandKind.Close : OfficePathCommandKind.LineTo);
            if (command.Kind == OfficePathCommandKind.Close) continue;
            Include(command.Point);
            if (command.Kind == OfficePathCommandKind.CubicBezierTo) { Include(command.ControlPoint1); Include(command.ControlPoint2); }
        }
        double tolerance = Math.Max(FrameWidth, FrameHeight) * 1e-9D;
        bool Same(double left, double right) => Math.Abs(left - right) <= tolerance;
        // A polygon has the size of its points, so only one that fills the frame can stand for the shape.
        if (straight && Same(minX, 0D) && Same(minY, 0D) && Same(maxX, FrameWidth) && Same(maxY, FrameHeight))
            return OfficeShape.Polygon(commands.Where(command => command.Kind != OfficePathCommandKind.Close).Select(command => command.Point));
        OfficeShape path = OfficeShape.Path(FrameWidth, FrameHeight, commands);
        path.PathLeavesFrame = minX < -tolerance || minY < -tolerance || maxX > FrameWidth + tolerance || maxY > FrameHeight + tolerance;
        return path;
    }
}
