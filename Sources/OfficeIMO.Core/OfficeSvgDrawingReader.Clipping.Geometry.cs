using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    /// <summary>Whether browsers paint nothing for a shape either, because it has no size, no length or no data.</summary>
    private static bool IsUnpaintedSvgGeometry(XElement element, string name, in SvgPaintContext style, double width, double height) {
        // Round and square caps turn a line without length into a dot.
        bool caps = style.LineCap != OfficeStrokeLineCap.Butt;
        switch (name) {
            case "path":
                string? data = element.Attribute("d")?.Value;
                return string.IsNullOrWhiteSpace(data) ||
                    OfficeSvgPathDataParser.TryParse(data, MaximumSvgPathCommands, out IReadOnlyList<OfficePathCommand> commands, out _, allowEmptyGeometry: true) && commands.All(command => command.Kind == OfficePathCommandKind.MoveTo || !caps && command.Kind == OfficePathCommandKind.Close);
            case "polyline":
            case "polygon":
                string? points = element.Attribute("points")?.Value;
                return string.IsNullOrWhiteSpace(points) ||
                    TryParseNumberList(points, MaximumSvgPathCommands, out IReadOnlyList<double> values) && (values.Count < 2 || values.Count < 4 && name == "polyline" ||
                    !caps && !values.Where((value, index) => value != values[index % 2]).Any());
            case "line":
                return !caps && new[] { "x1", "y1", "x2", "y2" }.All(side => TryViewportLength(element.Attribute(side)?.Value ?? "0", width, out _, out _));
            default:
                return IsEmptySvgClipGeometry(element, width, height);
        }
    }

    private static bool IsEmptySvgClipGeometry(XElement element, double width, double height) {
        bool IsAutoOrMissing(string name) {
            string? authored = ReadPresentationProperty(element, name);
            return string.IsNullOrWhiteSpace(authored) ||
                string.Equals(authored, "auto", StringComparison.OrdinalIgnoreCase);
        }
        bool IsNonPositive(string name, double reference, bool absentIsZero) {
            string? authored = ReadPresentationProperty(element, name);
            if (IsAutoOrMissing(name)) return absentIsZero;
            return TryViewportLength(authored, reference, out double value, out _) && value <= 0D;
        }
        bool IsEllipseAuto(string name, double reference) {
            if (IsAutoOrMissing(name)) return true;
            string? authored = ReadPresentationProperty(element, name);
            // SVG ignores an illegal negative ellipse radius; its used value falls back to auto.
            return TryViewportLength(authored, reference, out double value, out _) && value < 0D;
        }
        bool IsEllipseZero(string name, double reference) {
            if (IsEllipseAuto(name, reference)) return false;
            return TryViewportLength(ReadPresentationProperty(element, name), reference, out double value, out _) && value == 0D;
        }
        return element.Name.LocalName switch {
            "rect" => IsNonPositive("width", width, absentIsZero: true) ||
                      IsNonPositive("height", height, absentIsZero: true),
            "circle" => IsNonPositive("r", NormalizedSvgDiagonal(width, height), absentIsZero: true),
            "ellipse" => IsEllipseZero("rx", width) ||
                         IsEllipseZero("ry", height) ||
                         (IsEllipseAuto("rx", width) && IsEllipseAuto("ry", height)),
            "line" => true,
            "path" => IsEmptySvgClipPath(element),
            "polygon" => string.IsNullOrWhiteSpace(element.Attribute("points")?.Value),
            _ => false
        };
    }

    private static bool IsEmptySvgClipPath(XElement element) {
        string? data = element.Attribute("d")?.Value;
        return string.IsNullOrWhiteSpace(data) ||
            OfficeSvgPathDataParser.TryParse(data, MaximumSvgPathCommands, out var commands, out _, allowEmptyGeometry: true) &&
            commands.All(command => command.Kind is OfficePathCommandKind.MoveTo or OfficePathCommandKind.Close);
    }

    // Transform the clip geometry, not the painted canvas. Inverse-transforming a fixed-size
    // intermediate bitmap would discard valid paint before the final clip can see it.
    private static bool TryCreateDestinationSvgClip(OfficeDrawingShape shape, OfficeTransform transform,
        out OfficeClipPath? path, out double x, out double y) {
        x = shape.X;
        y = shape.Y;
        if (shape.Shape.Kind == OfficeShapeKind.Path)
            path = OfficeClipPath.Path(CloseSvgClipContours(shape.Shape.PathCommands), shape.Shape.FillRule);
        else if (!TryCreateShapeClipPath(shape.Shape, out path)) return false;
        return TryTransformSvgClip(ref path, ref x, ref y, transform);
    }

    private static bool TryTransformSvgClip(ref OfficeClipPath? path, ref double x, ref double y, OfficeTransform transform) {
        if (transform == OfficeTransform.Identity) return true;
        IEnumerable<OfficePathCommand> source;
        if (path!.Kind == OfficeClipPathKind.Path) source = path.Commands;
        else {
            IReadOnlyList<OfficePoint> points = CreateRoundedStrokeContour(path.Width, path.Height,
                path.Kind == OfficeClipPathKind.RoundedRectangle ? path.CornerRadius : 0D);
            source = points.Select((point, index) => index == 0 ? OfficePathCommand.MoveTo(point) : OfficePathCommand.LineTo(point))
                .Concat(new[] { OfficePathCommand.Close() });
        }
        OfficeTransform coordinates = OfficeTransform.Translate(x, y).Then(transform);
        var commands = new List<OfficePathCommand>();
        double left = double.PositiveInfinity, top = double.PositiveInfinity;
        double right = double.NegativeInfinity, bottom = double.NegativeInfinity;
        foreach (OfficePathCommand command in source) {
            OfficePathCommand mapped = command.Kind switch {
                OfficePathCommandKind.MoveTo => OfficePathCommand.MoveTo(coordinates.TransformPoint(command.Point)),
                OfficePathCommandKind.LineTo => OfficePathCommand.LineTo(coordinates.TransformPoint(command.Point)),
                OfficePathCommandKind.QuadraticBezierTo => OfficePathCommand.QuadraticBezierTo(
                    coordinates.TransformPoint(command.ControlPoint1), coordinates.TransformPoint(command.Point)),
                OfficePathCommandKind.CubicBezierTo => OfficePathCommand.CubicBezierTo(
                    coordinates.TransformPoint(command.ControlPoint1), coordinates.TransformPoint(command.ControlPoint2),
                    coordinates.TransformPoint(command.Point)),
                _ => OfficePathCommand.Close()
            };
            commands.Add(mapped);
            IncludeCommandBounds(mapped, ref left, ref top, ref right, ref bottom);
        }
        if (double.IsNaN(left) || double.IsInfinity(left) || double.IsNaN(top) || double.IsInfinity(top) ||
            right <= left || bottom <= top) return false;
        for (int index = 0; index < commands.Count; index++) commands[index] = commands[index].Translate(left, top);
        path = OfficeClipPath.Path(commands, path.FillRule);
        x = left;
        y = top;
        return true;
    }

    private static IEnumerable<OfficePathCommand> CloseSvgClipContours(IEnumerable<OfficePathCommand> commands) {
        bool open = false;
        foreach (OfficePathCommand command in commands) {
            if (command.Kind == OfficePathCommandKind.MoveTo && open) yield return OfficePathCommand.Close();
            yield return command;
            if (command.Kind == OfficePathCommandKind.MoveTo) open = true;
            else if (command.Kind == OfficePathCommandKind.Close) open = false;
        }
        if (open) yield return OfficePathCommand.Close();
    }
}
