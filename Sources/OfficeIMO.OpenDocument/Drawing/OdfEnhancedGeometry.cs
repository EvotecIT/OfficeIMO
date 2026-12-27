using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

/// <summary>One separately painted part of a custom shape, in points from the top-left corner of the shape.</summary>
internal sealed class OdfEnhancedPath {
    internal OdfEnhancedPath(IReadOnlyList<OfficePathCommand> commands, bool filled, bool stroked, double luminance) {
        Commands = commands; Filled = filled; Stroked = stroked; Luminance = luminance;
    }
    internal IReadOnlyList<OfficePathCommand> Commands { get; }
    internal bool Filled { get; }
    internal bool Stroked { get; }
    /// <summary>How much the fill is lightened (above zero) or darkened (below zero).</summary>
    internal double Luminance { get; }
}

/// <summary>Reads the outline, text area and glue points of a custom shape, with its equations evaluated for the size of the shape.</summary>
internal sealed class OdfEnhancedGeometry {
    private const int MaxTextLength = 1024 * 1024;
    private const double HundredthMillimetersPerPoint = 2540D / 72D;
    private readonly OdfEnhancedFormulas _formulas;
    private readonly double _width, _height, _left, _top, _boxWidth, _boxHeight, _extraX, _extraY;
    private readonly double? _stretchX, _stretchY;
    private readonly bool _mirrorX, _mirrorY;

    internal IReadOnlyList<OdfEnhancedPath> Paths { get; }
    /// <summary>Where the text goes, in points from the top-left corner of the shape, or null for the whole shape.</summary>
    internal (double Left, double Top, double Width, double Height)? TextArea { get; }
    internal IReadOnlyList<OfficePoint> GluePoints { get; }

    private OdfEnhancedGeometry(XElement geometry, double width, double height) {
        _width = width; _height = height;
        (_left, _top, _boxWidth, _boxHeight) = ReadViewBox((string?)geometry.Attribute(OdfNamespaces.Svg + "viewBox"));
        // A view box without a size counts in hundredths of a millimeter of the shape itself.
        if (_boxWidth == 0D) _boxWidth = Math.Max(1D, width * HundredthMillimetersPerPoint);
        if (_boxHeight == 0D) _boxHeight = Math.Max(1D, height * HundredthMillimetersPerPoint);
        _mirrorX = ReadBoolean(geometry, "mirror-horizontal"); _mirrorY = ReadBoolean(geometry, "mirror-vertical");
        _stretchX = ReadStretchPoint(geometry, "path-stretchpoint-x"); _stretchY = ReadStretchPoint(geometry, "path-stretchpoint-y");
        // Past a stretch point the path moves away with the edge instead of being scaled.
        if (_stretchX.HasValue && height > 0D) _extraX = Math.Max(0D, _boxHeight * width / height - _boxWidth);
        if (_stretchY.HasValue && width > 0D) _extraY = Math.Max(0D, _boxWidth * height / width - _boxHeight);
        _formulas = new OdfEnhancedFormulas(geometry, new Dictionary<string, double>(StringComparer.Ordinal) {
            ["pi"] = Math.PI, ["left"] = _left, ["top"] = _top, ["right"] = _left + _boxWidth, ["bottom"] = _top + _boxHeight,
            ["xstretch"] = _stretchX ?? 0D, ["ystretch"] = _stretchY ?? 0D, ["hasstroke"] = 1D, ["hasfill"] = 1D,
            ["width"] = _boxWidth, ["height"] = _boxHeight,
            ["logwidth"] = width * HundredthMillimetersPerPoint, ["logheight"] = height * HundredthMillimetersPerPoint
        });
        Paths = ReadPaths((string?)geometry.Attribute(OdfNamespaces.DrawOoo + "enhanced-path") ?? (string?)geometry.Attribute(OdfNamespaces.Draw + "enhanced-path")
            ?? throw new NotSupportedException("Custom-shape projection requires an explicit enhanced path; named presets are not substituted."),
            _formulas.ReadParameters((string?)geometry.Attribute(OdfNamespaces.DrawOoo + "sub-view-size")));
        List<double> area = _formulas.ReadParameters((string?)geometry.Attribute(OdfNamespaces.Draw + "text-areas"));
        if (area.Count >= 4) {
            OfficePoint first = Map(area[0], area[1]), second = Map(area[2], area[3]);
            double areaWidth = Math.Abs(second.X - first.X), areaHeight = Math.Abs(second.Y - first.Y);
            if (areaWidth > 0D && areaHeight > 0D) TextArea = (Math.Min(first.X, second.X), Math.Min(first.Y, second.Y), areaWidth, areaHeight);
        }
        GluePoints = ReadGluePoints(geometry);
    }

    internal static OdfEnhancedGeometry Read(XElement shape, double width, double height) => new(
        shape.Element(OdfNamespaces.Draw + "enhanced-geometry") ?? throw new NotSupportedException("Custom-shape projection requires explicit enhanced geometry."),
        width, height);

    internal static bool IsExtruded(XElement shape) =>
        shape.Element(OdfNamespaces.Draw + "enhanced-geometry") is { } geometry && ReadBoolean(geometry, "extrusion");

    private List<OfficePoint> ReadGluePoints(XElement geometry) {
        var points = new List<OfficePoint>();
        List<double> values = _formulas.ReadParameters((string?)geometry.Attribute(OdfNamespaces.Draw + "glue-points"));
        for (int i = 0; i + 1 < values.Count; i += 2) points.Add(Map(values[i], values[i + 1]));
        if (points.Count == 0 && (string?)geometry.Attribute(OdfNamespaces.Draw + "glue-point-type") == "segments")
            points.AddRange(Paths.SelectMany(static path => path.Commands).Where(static command => command.Kind != OfficePathCommandKind.Close).Select(static command => command.Point));
        return points;
    }

    private OfficePoint Map(double x, double y) {
        // Dividing first maps declared edges to exactly 0 and 1. Multiplying first can round a valid edge beyond the canvas.
        if (x > _stretchX) x += _extraX;
        if (y > _stretchY) y += _extraY;
        x = (x - _left) / (_boxWidth + _extraX); y = (y - _top) / (_boxHeight + _extraY);
        return new OfficePoint((_mirrorX ? 1 - x : x) * _width, (_mirrorY ? 1 - y : y) * _height);
    }

    private IReadOnlyList<OdfEnhancedPath> ReadPaths(string data, List<double> sizes) {
        if (data.Length > MaxTextLength) throw new InvalidDataException("Enhanced path data exceeds 1 MiB.");
        var paths = new List<OdfEnhancedPath>();
        var pen = new Pen();
        int position = 0, total = 0;
        double[] values = new double[8];
        while (true) {
            OdfEnhancedFormulas.SkipSeparators(data, ref position);
            if (position >= data.Length) break;
            char command = data[position++];
            switch (command) {
                case 'N': Finish(); continue;
                case 'Z': pen.Close(); continue;
                case 'F': pen.Filled = false; continue;
                case 'S': pen.Stroked = false; continue;
                case 'H': pen.Luminance = -0.4; continue;
                case 'I': pen.Luminance = -0.2; continue;
                case 'J': pen.Luminance = 0.4; continue;
                case 'K': pen.Luminance = 0.2; continue;
            }
            int count = command switch {
                'M' or 'L' or 'X' or 'Y' => 2, 'G' or 'Q' => 4, 'C' or 'T' or 'U' => 6, 'A' or 'B' or 'V' or 'W' => 8,
                _ => throw new NotSupportedException("Unknown enhanced path command: " + command + ".")
            };
            bool horizontal = command == 'X', repeated = false;
            while (true) {
                OdfEnhancedFormulas.SkipSeparators(data, ref position);
                if (position >= data.Length || data[position] is >= 'A' and <= 'Z') {
                    if (repeated) break;
                    throw new FormatException("Enhanced path command has no coordinates.");
                }
                for (int i = 0; i < count; i++) {
                    OdfEnhancedFormulas.SkipSeparators(data, ref position);
                    if (position >= data.Length) throw new FormatException("Incomplete enhanced path coordinates.");
                    values[i] = _formulas.ReadParameter(data, ref position);
                }
                int before = pen.Commands.Count;
                switch (command) {
                    case 'M' when !repeated: pen.Move(values[0], values[1]); break;
                    case 'M' or 'L': pen.Line(values[0], values[1]); break;
                    case 'C': pen.Cubic(values[0], values[1], values[2], values[3], values[4], values[5]); break;
                    case 'Q': pen.Quadratic(values[0], values[1], values[2], values[3]); break;
                    case 'X' or 'Y': pen.Quadrant(values[0], values[1], horizontal); horizontal = !horizontal; break;
                    case 'T' or 'U': pen.Ellipse(values, command == 'U'); break;
                    case 'G': pen.ArcFromPen(values[0], values[1], values[2], values[3]); break;
                    default: pen.BoxArc(values, command is 'B' or 'V', command is 'V' or 'W'); break;
                }
                repeated = true;
                total += pen.Commands.Count - before;
                if (total > OdgShape.MaximumGeometryItems) throw new InvalidDataException("Enhanced path data exceeds the geometry command limit.");
            }
            // The same quadrant letter again only continues the alternation.
            while (command is 'X' or 'Y' && position < data.Length && data[position] == command) {
                position++;
                OdfEnhancedFormulas.SkipSeparators(data, ref position);
                double x = _formulas.ReadParameter(data, ref position);
                OdfEnhancedFormulas.SkipSeparators(data, ref position);
                double y = _formulas.ReadParameter(data, ref position);
                pen.Quadrant(x, y, horizontal); horizontal = !horizontal;
                if (++total > OdgShape.MaximumGeometryItems) throw new InvalidDataException("Enhanced path data exceeds the geometry command limit.");
                OdfEnhancedFormulas.SkipSeparators(data, ref position);
            }
        }
        Finish();
        return paths;

        void Finish() {
            if (pen.Commands.Any(static command => command.Kind != OfficePathCommandKind.MoveTo)) {
                int index = paths.Count * 2;
                Func<OfficePoint, OfficePoint> map = point => Map(point.X, point.Y);
                // Parts of a shape can count in units of their own.
                if (index + 1 < sizes.Count && sizes[index] > 0D && sizes[index + 1] > 0D) {
                    double width = sizes[index], height = sizes[index + 1];
                    map = point => new OfficePoint((_mirrorX ? 1 - point.X / width : point.X / width) * _width,
                        (_mirrorY ? 1 - point.Y / height : point.Y / height) * _height);
                }
                paths.Add(new OdfEnhancedPath(pen.Commands.Select(command => command.Kind switch {
                    OfficePathCommandKind.MoveTo => OfficePathCommand.MoveTo(map(command.Point)),
                    OfficePathCommandKind.LineTo => OfficePathCommand.LineTo(map(command.Point)),
                    OfficePathCommandKind.QuadraticBezierTo => OfficePathCommand.QuadraticBezierTo(map(command.ControlPoint1), map(command.Point)),
                    OfficePathCommandKind.CubicBezierTo => OfficePathCommand.CubicBezierTo(map(command.ControlPoint1), map(command.ControlPoint2), map(command.Point)),
                    _ => command
                }).ToArray(), pen.Filled, pen.Stroked, pen.Luminance));
            }
            pen = new Pen();
        }
    }

    private static (double, double, double, double) ReadViewBox(string? value) {
        if (value == null) return (0D, 0D, 21600D, 21600D);
        string[] parts = value.Split(new[] { ' ', ',', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        var numbers = new double[4];
        for (int i = 0; i < 4; i++)
            if (parts.Length != 4 || !double.TryParse(parts[i], NumberStyles.Float, CultureInfo.InvariantCulture, out numbers[i]) || double.IsInfinity(numbers[i]) || double.IsNaN(numbers[i]))
                throw new FormatException("Invalid enhanced geometry view box.");
        return numbers[2] >= 0D && numbers[3] >= 0D ? (numbers[0], numbers[1], numbers[2], numbers[3]) : throw new FormatException("Invalid enhanced geometry view box.");
    }

    private static double? ReadStretchPoint(XElement geometry, string name) =>
        double.TryParse((string?)geometry.Attribute(OdfNamespaces.Draw + name), NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ? value : null;

    private static bool ReadBoolean(XElement geometry, string name) => (string?)geometry.Attribute(OdfNamespaces.Draw + name) switch {
        null or "false" or "0" => false,
        "true" or "1" => true,
        _ => throw new FormatException("Invalid enhanced geometry boolean: " + name + ".")
    };

    /// <summary>Collects one paint set in view-box units. Angles grow clockwise, because y grows downwards.</summary>
    private sealed class Pen {
        internal readonly List<OfficePathCommand> Commands = new();
        internal bool Filled = true, Stroked = true;
        internal double Luminance;
        private OfficePoint _current, _origin;
        private bool _open;

        internal void Move(double x, double y) {
            _current = _origin = new OfficePoint(x, y);
            Commands.Add(OfficePathCommand.MoveTo(_current));
            _open = true;
        }

        internal void Close() {
            if (_open) Commands.Add(OfficePathCommand.Close());
            _current = _origin;
            _open = false;
        }

        internal void Line(double x, double y) {
            Continue();
            _current = new OfficePoint(x, y);
            Commands.Add(OfficePathCommand.LineTo(_current));
        }

        internal void Quadratic(double x1, double y1, double x, double y) {
            Continue();
            _current = new OfficePoint(x, y);
            Commands.Add(OfficePathCommand.QuadraticBezierTo(new OfficePoint(x1, y1), _current));
        }

        internal void Cubic(double x1, double y1, double x2, double y2, double x, double y) {
            Continue();
            _current = new OfficePoint(x, y);
            Commands.Add(OfficePathCommand.CubicBezierTo(new OfficePoint(x1, y1), new OfficePoint(x2, y2), _current));
        }

        /// <summary>A quarter ellipse to a point, leaving the pen horizontally or vertically.</summary>
        internal void Quadrant(double x, double y, bool horizontal) {
            // A quarter turn uses a cubic tangent length of 4/3 tan(pi/8).
            const double k = 0.5522847498307936;
            double dx = (x - _current.X) * k, dy = (y - _current.Y) * k;
            if (dx == 0D || dy == 0D) Line(x, y);
            else if (horizontal) Cubic(_current.X + dx, _current.Y, x, y - dy, x, y);
            else Cubic(_current.X, _current.Y + dy, x - dx, y, x, y);
        }

        /// <summary>Center, radii and two angles in degrees, drawn clockwise.</summary>
        internal void Ellipse(double[] values, bool move) {
            double radiusX = Math.Abs(values[2]), radiusY = Math.Abs(values[3]), turn = Math.Abs(values[5] - values[4]);
            double start = Parameter(values[4], radiusX, radiusY);
            double finish = turn >= 360D ? start + 2D * Math.PI : turn == 0D ? start : Parameter(values[5], radiusX, radiusY);
            if (finish < start) finish += 2D * Math.PI;
            Arc(values[0], values[1], radiusX, radiusY, start, finish - start, move, connect: true);
        }

        /// <summary>An arc that starts at the pen, with radii, a start angle and a sweep in degrees.</summary>
        internal void ArcFromPen(double radiusX, double radiusY, double startDegrees, double sweepDegrees) {
            radiusX = Math.Abs(radiusX); radiusY = Math.Abs(radiusY);
            if (radiusX == 0D && radiusY == 0D || sweepDegrees == 0D) return;
            Continue();
            sweepDegrees = Math.Max(-360D, Math.Min(360D, sweepDegrees));
            double start = Parameter(startDegrees, radiusX, radiusY), sweep;
            if (Math.Abs(sweepDegrees) == 360D) sweep = Math.Sign(sweepDegrees) * 2D * Math.PI;
            else {
                sweep = Parameter(startDegrees + sweepDegrees, radiusX, radiusY) - start;
                if (sweepDegrees > 0D && sweep < 0D) sweep += 2D * Math.PI;
                if (sweepDegrees < 0D && sweep > 0D) sweep -= 2D * Math.PI;
            }
            Arc(_current.X - radiusX * Math.Cos(start), _current.Y - radiusY * Math.Sin(start), radiusX, radiusY, start, sweep, move: false, connect: false);
        }

        /// <summary>An arc of the ellipse in a box, between the directions from its center to two points.</summary>
        internal void BoxArc(double[] values, bool move, bool clockwise) {
            double x = (values[0] + values[2]) / 2D, y = (values[1] + values[3]) / 2D;
            double radiusX = Math.Abs(values[2] - values[0]) / 2D, radiusY = Math.Abs(values[3] - values[1]) / 2D;
            double start = Direction(values[4], values[5]), sweep = Direction(values[6], values[7]) - start;
            if (clockwise && sweep <= 0D) sweep += 2D * Math.PI;
            if (!clockwise && sweep >= 0D) sweep -= 2D * Math.PI;
            Arc(x, y, radiusX, radiusY, start, sweep, move, connect: true);

            double Direction(double pointX, double pointY) => Math.Atan2((pointY - y) * radiusX, (pointX - x) * radiusY);
        }

        private void Arc(double x, double y, double radiusX, double radiusY, double start, double sweep, bool move, bool connect) {
            OfficePoint first = PointAt(start);
            if (move) Move(first.X, first.Y);
            else if (connect) Line(first.X, first.Y);
            if (sweep == 0D) return;
            if (radiusX == 0D || radiusY == 0D) {
                OfficePoint last = PointAt(start + sweep);
                Line(last.X, last.Y);
                return;
            }
            List<OfficePathCommand> curves = OfficeGeometry.CreateEllipticalArcCubicBezierCommands(first, radiusX, radiusY, start, sweep);
            // A sweep below the curve tolerance still moves the pen.
            if (curves.Count == 0) {
                OfficePoint last = PointAt(start + sweep);
                Line(last.X, last.Y);
            }
            foreach (OfficePathCommand curve in curves)
                Cubic(Snap(curve.ControlPoint1.X, x, radiusX), Snap(curve.ControlPoint1.Y, y, radiusY), Snap(curve.ControlPoint2.X, x, radiusX),
                    Snap(curve.ControlPoint2.Y, y, radiusY), Snap(curve.Point.X, x, radiusX), Snap(curve.Point.Y, y, radiusY));

            OfficePoint PointAt(double angle) => new(Snap(x + radiusX * Math.Cos(angle), x, radiusX), Snap(y + radiusY * Math.Sin(angle), y, radiusY));
        }

        /// <summary>Gives the axis points of an ellipse their exact coordinates, so an ellipse that fills its box stays inside it.</summary>
        private static double Snap(double value, double center, double radius) {
            double tolerance = 1e-12 * Math.Max(1D, Math.Abs(center) + radius);
            foreach (double axis in new[] { center - radius, center, center + radius })
                if (Math.Abs(value - axis) <= tolerance) return axis;
            return value;
        }

        /// <summary>The ellipse parameter of a direction given in degrees.</summary>
        private static double Parameter(double degrees, double radiusX, double radiusY) {
            if (degrees % 90D == 0D) return (degrees % 360D + 360D) % 360D / 90D * (Math.PI / 2D);
            double radians = degrees % 360D * Math.PI / 180D;
            double value = Math.Atan2(radiusX * Math.Sin(radians), radiusY * Math.Cos(radians));
            return value < 0D ? value + 2D * Math.PI : value;
        }

        private void Continue() {
            if (!_open) Move(_current.X, _current.Y);
        }
    }
}
