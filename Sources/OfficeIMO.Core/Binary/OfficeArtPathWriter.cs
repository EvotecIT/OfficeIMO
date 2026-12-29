namespace OfficeIMO.Drawing.Binary;

/// <summary>Writes the outline of a shape as the paths of an OfficeArt freeform.</summary>
internal static class OfficeArtPathWriter {
    private const double EmusPerPoint = 12700D;
    private const ushort MoveTo = 0x4000, Close = 0x6001, End = 0x8000, NoFill = 0xAA00, NoLine = 0xAB00;
    private const int LineSegment = 0, CurveSegment = 1;

    /// <summary>Adds the paths of an outline, or returns false when it has none that the format can hold.</summary>
    /// <param name="properties">The table that gets the paths.</param>
    /// <param name="geometry">The outline, in points.</param>
    /// <param name="width">Width of the shape in points.</param>
    /// <param name="height">Height of the shape in points.</param>
    /// <param name="writesTextArea">Whether the shape has text, which needs the place of its text area when it isn't the whole shape.</param>
    internal static bool TryAdd(OfficeArtPropertyTableWriter properties, OfficePresetGeometry geometry, double width, double height, bool writesTextArea) {
        var points = new List<(int X, int Y)>();
        var segments = new List<ushort>();
        foreach (OfficePresetPart part in geometry.Parts) {
            if (ReadPath(part.Shape) is not { Count: > 0 } commands) continue;
            if (commands[0].Kind != OfficePathCommandKind.MoveTo) return false;
            AddPath(commands, points, segments);
            if (part.Fill == OfficePresetPartFill.None || part.Shape.Kind == OfficeShapeKind.Line) segments.Add(NoFill);
            if (!part.Stroked) segments.Add(NoLine);
            segments.Add(End);
        }
        if (points.Count is 0 or > ushort.MaxValue || segments.Count > ushort.MaxValue) return false;

        byte[] vertices = OfficeArtPropertyTableWriter.CreateArray(points.Count, 8), order = OfficeArtPropertyTableWriter.CreateArray(segments.Count, 2);
        for (int index = 0; index < points.Count; index++) WritePoint(vertices, 6 + index * 8, points[index]);
        for (int index = 0; index < segments.Count; index++) OfficeArtPropertyTableWriter.WriteUInt16(order, 6 + index * 2, segments[index]);
        properties.Add(0x0142, Math.Max(1, ToEmu(width)));
        properties.Add(0x0143, Math.Max(1, ToEmu(height)));
        properties.Add(0x0144, 4U);
        properties.AddData(0x0145, vertices);
        properties.AddData(0x0146, order);
        var area = geometry.TextArea;
        if (writesTextArea && area.Width > 0D && area.Height > 0D && (area.X != 0D || area.Y != 0D || area.Width != width || area.Height != height)) {
            byte[] rectangle = OfficeArtPropertyTableWriter.CreateArray(1, 16);
            WritePoint(rectangle, 6, (ToEmu(area.X), ToEmu(area.Y)));
            WritePoint(rectangle, 14, (ToEmu(area.X + area.Width), ToEmu(area.Y + area.Height)));
            properties.AddData(0x0157, rectangle);
        }
        return true;
    }

    private static void AddPath(IReadOnlyList<OfficePathCommand> commands, List<(int X, int Y)> points, List<ushort> segments) {
        OfficePoint current = default, start = default;
        bool closed = false;
        foreach (OfficePathCommand command in commands) {
            if (closed && command.Kind is not (OfficePathCommandKind.MoveTo or OfficePathCommandKind.Close)) Move(start);
            closed = false;
            switch (command.Kind) {
                case OfficePathCommandKind.MoveTo:
                    Move(command.Point);
                    start = command.Point;
                    break;
                case OfficePathCommandKind.LineTo:
                    Draw(LineSegment, command.Point);
                    break;
                case OfficePathCommandKind.QuadraticBezierTo:
                    OfficePoint control = command.ControlPoint1;
                    Draw(CurveSegment, Toward(current, control), Toward(command.Point, control), command.Point);
                    break;
                case OfficePathCommandKind.CubicBezierTo:
                    Draw(CurveSegment, command.ControlPoint1, command.ControlPoint2, command.Point);
                    break;
                default:
                    segments.Add(Close);
                    closed = true;
                    current = start;
                    continue;
            }
            current = command.Point;
        }

        void Move(OfficePoint point) {
            points.Add((ToEmu(point.X), ToEmu(point.Y)));
            segments.Add(MoveTo);
        }

        // Lines and curves that follow each other share one entry.
        void Draw(int kind, params OfficePoint[] through) {
            foreach (OfficePoint point in through) points.Add((ToEmu(point.X), ToEmu(point.Y)));
            int last = segments.Count - 1;
            if (segments[last] >> 13 == kind && (segments[last] & 0x1FFF) is > 0 and < 0x1FFF) segments[last]++;
            else segments.Add((ushort)(kind << 13 | 1));
        }

        static OfficePoint Toward(OfficePoint from, OfficePoint control) =>
            new(from.X + (control.X - from.X) * 2D / 3D, from.Y + (control.Y - from.Y) * 2D / 3D);
    }

    private static IReadOnlyList<OfficePathCommand>? ReadPath(OfficeShape shape) {
        if (shape.Kind == OfficeShapeKind.Path) return shape.PathCommands;
        if (shape.Kind == OfficeShapeKind.Line) return shape.Points.Select(static (point, index) => index == 0 ? OfficePathCommand.MoveTo(point) : OfficePathCommand.LineTo(point)).ToArray();
        if (shape.Kind is OfficeShapeKind.Rectangle or OfficeShapeKind.RoundedRectangle) {
            return OfficeShapePresets.CreateRoundedRectanglePath(shape.Width, shape.Height, shape.Kind == OfficeShapeKind.Rectangle ? 0D : shape.CornerRadius);
        }
        return OfficeSvgDrawingReader.TryCreateShapeClipPath(shape, out OfficeClipPath? path) && path!.Kind == OfficeClipPathKind.Path ? path.Commands : null;
    }

    private static void WritePoint(byte[] data, int offset, (int X, int Y) point) {
        OfficeArtPropertyTableWriter.WriteUInt32(data, offset, unchecked((uint)point.X));
        OfficeArtPropertyTableWriter.WriteUInt32(data, offset + 4, unchecked((uint)point.Y));
    }

    // The values next to the lowest integer stand for formulas, and no shape reaches that far.
    private static int ToEmu(double value) => (int)Math.Max(-1E9D, Math.Min(1E9D, Math.Round(value * EmusPerPoint)));
}
