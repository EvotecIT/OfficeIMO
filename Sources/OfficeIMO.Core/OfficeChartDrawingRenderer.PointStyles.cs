namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private const string AreaPointStyleWarning = "Per-point area styles are not applied by the shared renderer; the series fill remains in use.";

    private static bool HasUnsupportedAreaPointStyles(OfficeChartSnapshot snapshot) => snapshot.Data.Series.Any(series =>
        IsAreaChart(series.ChartType ?? snapshot.ChartType) && series.PointStyles?.Any(style => style != null &&
            (style.NoFill || style.FillColor.HasValue || style.Hatch.HasValue || style.OutlineColor.HasValue ||
                style.OutlineWidth.HasValue || style.ShowOutline.HasValue || style.OutlineJoin.HasValue)) == true);

    private static OfficeChartPointStyle? GetPointStyle(OfficeSeries series, int index) {
        var point = GetPointStyle(series.PointStyles, index);
        if (series.PointColors != null && index >= 0 && index < series.PointColors.Count &&
            series.PointColors[index] is OfficeColor color)
            point = OfficeChartPointStyle.Inherit(point, new OfficeChartPointStyle(fillColor: color));
        return OfficeChartPointStyle.Inherit(point, series.SeriesStyle);
    }

    private static OfficeChartPointStyle? GetPointStyle(IReadOnlyList<OfficeChartPointStyle?>? styles, int index) =>
        styles != null && index >= 0 && index < styles.Count ? styles[index] : null;

    private static OfficeColor GetPointDataLabelColor(OfficeChartStyle style, OfficeSeries series,
        int index) {
        // Radial charts do not paint a separate plot-area rectangle.
        OfficeColor background = style.BackgroundColor;
        OfficeChartPointStyle? point = GetPointStyle(series, index);
        OfficeColor fill = point?.NoFill == true ? background : GetPointColor(style, series, index);
        background = CompositeLabelFill(fill, background);
        return GetReadableDataLabelColor(CompositeLabelFill(style.DataLabelFillColor ?? background, background));
    }

    private static OfficeColor CompositeLabelFill(OfficeColor fill, OfficeColor background) {
        double opacity = fill.A / 255D;
        return new OfficeColor(
            (byte)Math.Round(fill.R * opacity + background.R * (1 - opacity)),
            (byte)Math.Round(fill.G * opacity + background.G * (1 - opacity)),
            (byte)Math.Round(fill.B * opacity + background.B * (1 - opacity)));
    }

    private static void AddStyledPointShape(OfficeDrawing drawing, OfficeShape shape, double x, double y,
        OfficeColor color, OfficeChartPointStyle? style, OfficeColor? defaultOutline, double defaultWidth, bool spherical = false) {
        OfficeColor? fill = style?.NoFill == true ? null : style?.FillColor ?? color;
        OfficeColor? outline = style?.ShowOutline == false ? null : style?.OutlineColor ?? defaultOutline;
        if (style?.ShowOutline != false && (style?.ShowOutline == true || style?.OutlineWidth?.ToPoints() != null) && !outline.HasValue) outline = OfficeColor.Black;
        double width = style?.OutlineWidth?.ToPoints() ?? defaultWidth;
        if (outline.HasValue && width <= 0 && (style?.ShowOutline == true || style?.OutlineColor != null)) width = 0.75;
        OfficeShape baseShape = shape.Clone();
        baseShape.StrokeLineJoin = style?.OutlineJoin;
        baseShape.FillGradient = style?.GetFillGradient(shape.Width, shape.Height);
        if (spherical && fill.HasValue && baseShape.FillGradient == null && style?.Hatch == null) baseShape.FillRadialGradient = CreateSphereGradient(fill.Value);
        AddShape(drawing, baseShape, x, y, fill, style?.Hatch == null ? outline : null,
            style?.Hatch == null && outline.HasValue ? width : 0);
        AddShapeEffects(drawing, drawing.Elements.Count - 1, style);
        if (style?.Hatch is OfficeChartHatchPattern hatch && shape.Width > 0 && shape.Height > 0) {
            OfficeClipPath clip;
            if (shape.Kind == OfficeShapeKind.Ellipse) {
                clip = OfficeClipPath.Path(OfficeShapePresets.CreateEllipsePath(shape.Width / 2D, shape.Height / 2D,
                    shape.Width / 2D, shape.Height / 2D, clockwise: true));
            } else if (shape.Kind == OfficeShapeKind.Path) clip = OfficeClipPath.Path(shape.PathCommands);
            else if (shape.Kind == OfficeShapeKind.Polygon) {
                var commands = shape.Points.Select((point, index) => index == 0 ? OfficePathCommand.MoveTo(point) : OfficePathCommand.LineTo(point)).ToList();
                commands.Add(OfficePathCommand.Close());
                clip = OfficeClipPath.Path(commands);
            } else clip = OfficeClipPath.Rectangle(shape.Width, shape.Height);
            AddPointHatch(drawing, x, y, shape.Width, shape.Height, clip, hatch, style.HatchColor!.Value);
            if (outline.HasValue) {
                shape.StrokeLineJoin = style?.OutlineJoin;
                AddShape(drawing, shape, x, y, null, outline, width);
            }
        }
    }

    private static void AddStyledPointPolygon(OfficeDrawing drawing, IReadOnlyList<OfficePoint> points,
        OfficeColor color, OfficeChartPointStyle? pointStyle, OfficeColor? defaultOutline, double defaultWidth) {
        OfficeColor? fill = pointStyle?.NoFill == true ? null : pointStyle?.FillColor ?? color;
        OfficeColor? outline = pointStyle?.ShowOutline == false ? null : pointStyle?.OutlineColor ?? defaultOutline;
        double outlineWidth = pointStyle?.OutlineWidth?.ToPoints() ?? defaultWidth;
        if (pointStyle?.ShowOutline != false && (pointStyle?.ShowOutline == true || pointStyle?.OutlineWidth?.ToPoints() != null) && !outline.HasValue) outline = OfficeColor.Black;
        if (outline.HasValue && outlineWidth <= 0 && (pointStyle?.ShowOutline == true || pointStyle?.OutlineColor != null)) outlineWidth = 0.75;
        // A polygon without an area adds no shape.
        int start = drawing.Elements.Count;
        if (pointStyle?.Hatch == null) {
            AddPolygonShape(drawing, points, fill, outline, outline.HasValue ? outlineWidth : 0,
                strokeLineJoin: pointStyle?.OutlineJoin, fillStyle: pointStyle);
            AddShapeEffects(drawing, start, pointStyle);
            return;
        }
        AddPolygonShape(drawing, points, fill, null, 0);
        AddShapeEffects(drawing, start, pointStyle);
        if (pointStyle?.Hatch is OfficeChartHatchPattern hatch) {
            AddPointHatch(drawing, points, hatch, pointStyle.HatchColor!.Value);
        }
        if (outline.HasValue && outlineWidth > 0) AddPolygonShape(drawing, points, null, outline, outlineWidth,
            strokeLineJoin: pointStyle?.OutlineJoin);
    }

    /// <summary>Adds a styled closed path, such as a pie slice, given in chart coordinates.</summary>
    private static void AddStyledPointPath(OfficeDrawing drawing, IReadOnlyList<OfficePathCommand> commands,
        OfficeColor color, OfficeChartPointStyle? pointStyle, OfficeColor? defaultOutline, double defaultWidth) {
        double minX = double.PositiveInfinity, minY = double.PositiveInfinity;
        double maxX = double.NegativeInfinity, maxY = double.NegativeInfinity;
        foreach (OfficePathCommand command in commands) {
            if (command.Kind == OfficePathCommandKind.Close) continue;
            Include(command.Point);
            if (command.Kind is OfficePathCommandKind.QuadraticBezierTo or OfficePathCommandKind.CubicBezierTo) Include(command.ControlPoint1);
            if (command.Kind == OfficePathCommandKind.CubicBezierTo) Include(command.ControlPoint2);
        }
        if (!(maxX > minX) || !(maxY > minY)) return;
        AddStyledPointShape(drawing, OfficeShape.Path(commands), minX, minY, color, pointStyle, defaultOutline, defaultWidth);

        void Include(OfficePoint point) {
            minX = Math.Min(minX, point.X); minY = Math.Min(minY, point.Y);
            maxX = Math.Max(maxX, point.X); maxY = Math.Max(maxY, point.Y);
        }
    }

    private static void AddPointSwatch(OfficeDrawing drawing, double x, double y, double size,
        OfficeColor color, OfficeChartPointStyle? style) {
        if (style == null) {
            AddShape(drawing, OfficeShape.Rectangle(size, size), x, y, color, null, 0);
            return;
        }
        AddStyledPointPolygon(drawing, new[] { new OfficePoint(x, y), new OfficePoint(x + size, y),
            new OfficePoint(x + size, y + size), new OfficePoint(x, y + size) }, color, style.WithoutShadow(),
            OfficeColor.White, 0.5D);
    }

    private static void AddPointHatch(OfficeDrawing drawing, IReadOnlyList<OfficePoint> points,
        OfficeChartHatchPattern hatch, OfficeColor color) {
        double left = points.Min(point => point.X), top = points.Min(point => point.Y);
        double width = points.Max(point => point.X) - left, height = points.Max(point => point.Y) - top;
        if (width <= 0 || height <= 0) return;
        var commands = new List<OfficePathCommand> { OfficePathCommand.MoveTo(points[0].X - left, points[0].Y - top) };
        for (int index = 1; index < points.Count; index++)
            commands.Add(OfficePathCommand.LineTo(points[index].X - left, points[index].Y - top));
        commands.Add(OfficePathCommand.Close());
        AddPointHatch(drawing, left, top, width, height, OfficeClipPath.Path(commands), hatch, color);
    }

    private static void AddPointHatch(OfficeDrawing drawing, double left, double top, double width, double height,
        OfficeClipPath clip, OfficeChartHatchPattern hatch, OfficeColor color) {
        var strokes = new OfficeDrawing(width, height);
        // Keep cost bounded for large chart frames while maintaining a readable normal-size hatch.
        double step = Math.Max(6, (width + height) / 512);
        if (hatch == OfficeChartHatchPattern.WideForwardDiagonal) step = Math.Max(7D, step);
        void Line(double x1, double y1, double x2, double y2) =>
            AddShape(strokes, OfficeShape.Line(x1, y1, x2, y2), Math.Min(x1, x2), Math.Min(y1, y2), null, color, 0.75);
        if (hatch == OfficeChartHatchPattern.Horizontal || hatch == OfficeChartHatchPattern.Cross)
            for (double y = Math.Min(step / 2, height / 2); y < height; y += step) Line(0, y, width, y);
        if (hatch == OfficeChartHatchPattern.Vertical || hatch == OfficeChartHatchPattern.Cross)
            for (double x = Math.Min(step / 2, width / 2); x < width; x += step) Line(x, 0, x, height);
        if (hatch == OfficeChartHatchPattern.ForwardDiagonal || hatch == OfficeChartHatchPattern.WideForwardDiagonal ||
            hatch == OfficeChartHatchPattern.DiagonalCross)
            for (double sum = Math.Min(step / 2, (width + height) / 2); sum < width + height; sum += step) {
                double x1 = Math.Max(0, sum - height), x2 = Math.Min(width, sum);
                Line(x1, sum - x1, x2, sum - x2);
            }
        if (hatch == OfficeChartHatchPattern.BackwardDiagonal || hatch == OfficeChartHatchPattern.DiagonalCross)
            for (double offset = Math.Min(-height + step / 2, (width - height) / 2); offset < width; offset += step) {
                double x1 = Math.Max(0, offset), x2 = Math.Min(width, offset + height);
                Line(x1, x1 - offset, x2, x2 - offset);
            }
        drawing.AddClippedDrawing(strokes, left, top, clip);
    }
}
