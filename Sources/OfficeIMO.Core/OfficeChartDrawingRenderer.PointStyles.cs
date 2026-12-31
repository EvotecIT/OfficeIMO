namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private const string AreaPointStyleWarning = "Per-point area styles are not applied by the shared renderer; the series fill remains in use.";

    private static bool HasUnsupportedAreaPointStyles(OfficeChartSnapshot snapshot) => snapshot.Data.Series.Any(series =>
        IsAreaChart(series.ChartType ?? snapshot.ChartType) && series.PointStyles?.Any(style => style != null &&
            (style.NoFill || style.FillColor.HasValue || style.Fill != null || style.OutlineColor.HasValue ||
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
        OfficeColor color, OfficeChartPointStyle? style, OfficeColor? defaultOutline, double defaultWidth, bool spherical = false,
        OfficeChartBarFrame? bar = null, bool slice = false) {
        OfficeChartFill? drawn = style?.Fill;
        OfficeColor? fill = style?.NoFill == true ? null : style?.FillColor ?? color;
        OfficeColor? outline = style?.ShowOutline == false ? null : style?.OutlineColor ?? defaultOutline;
        if (style?.ShowOutline != false && (style?.ShowOutline == true || style?.OutlineWidth?.ToPoints() != null) && !outline.HasValue) outline = OfficeColor.Black;
        double width = style?.OutlineWidth?.ToPoints() ?? defaultWidth;
        if (outline.HasValue && width <= 0 && (style?.ShowOutline == true || style?.OutlineColor != null)) width = 0.75;
        OfficeShape baseShape = shape.Clone();
        baseShape.StrokeLineJoin = style?.OutlineJoin;
        baseShape.FillGradient = style?.GetFillGradient(shape.Width, shape.Height);
        if (spherical && fill.HasValue && style?.HasDrawnFill != true) baseShape.FillRadialGradient = CreateSphereGradient(fill.Value);
        if (drawn is OfficeChartPathFill circles && UsesCircles(circles, shape, slice)) {
            baseShape.FillRadialGradient = circles.CreateCircles(shape.Width, shape.Height);
            drawn = null;
        }
        int added = drawing.Elements.Count;
        AddShape(drawing, baseShape, x, y, drawn == null ? fill : drawn.Base, drawn == null ? outline : null, drawn == null && outline.HasValue ? width : 0);
        AddShapeEffects(drawing, added, style);
        if (drawn == null) return;
        if (drawn.Base == null && drawing.Elements.Count > added && drawing.Elements[added] is OfficeDrawingShape { Shape: OfficeShape caster } &&
            style?.Effects?.Shadow is OfficeShadow shadow && drawn.ShadowOpacity > 0D) {
            // The shape shows only its shadow, since the background shows through the fill.
            caster.FillColor = drawn.Color;
            caster.FillOpacity = 0D;
            caster.StrokeOpacity = 0D;
            caster.Shadow = new OfficeShadow(shadow.Color, shadow.Opacity * drawn.ShadowOpacity, shadow.OffsetX, shadow.OffsetY, shadow.BlurRadius);
        }
        if (shape.Width > 0 && shape.Height > 0) AddShapeFill(drawing, shape, x, y, drawn, bar);
        if (outline.HasValue && width > 0D) {
            shape.StrokeLineJoin = style?.OutlineJoin;
            AddShape(drawing, shape, x, y, null, outline, width);
        }
    }

    private static void AddStyledPointPolygon(OfficeDrawing drawing, IReadOnlyList<OfficePoint> points,
        OfficeColor color, OfficeChartPointStyle? pointStyle, OfficeColor? defaultOutline, double defaultWidth) {
        if (pointStyle?.Fill != null) {
            double left = points.Min(point => point.X), top = points.Min(point => point.Y);
            // A polygon without an area adds no shape.
            if (points.Max(point => point.X) > left && points.Max(point => point.Y) > top)
                AddStyledPointShape(drawing, OfficeShape.Polygon(points), left, top, color, pointStyle, defaultOutline, defaultWidth);
            return;
        }
        OfficeColor? fill = pointStyle?.NoFill == true ? null : pointStyle?.FillColor ?? color;
        OfficeColor? outline = pointStyle?.ShowOutline == false ? null : pointStyle?.OutlineColor ?? defaultOutline;
        double outlineWidth = pointStyle?.OutlineWidth?.ToPoints() ?? defaultWidth;
        if (pointStyle?.ShowOutline != false && (pointStyle?.ShowOutline == true || pointStyle?.OutlineWidth?.ToPoints() != null) && !outline.HasValue) outline = OfficeColor.Black;
        if (outline.HasValue && outlineWidth <= 0 && (pointStyle?.ShowOutline == true || pointStyle?.OutlineColor != null)) outlineWidth = 0.75;
        int start = drawing.Elements.Count;
        AddPolygonShape(drawing, points, fill, outline, outline.HasValue ? outlineWidth : 0,
            strokeLineJoin: pointStyle?.OutlineJoin, fillStyle: pointStyle);
        AddShapeEffects(drawing, start, pointStyle);
    }

    /// <summary>Adds a styled closed path, such as a pie slice, given in chart coordinates.</summary>
    private static void AddStyledPointPath(OfficeDrawing drawing, IReadOnlyList<OfficePathCommand> commands,
        OfficeColor color, OfficeChartPointStyle? pointStyle, OfficeColor? defaultOutline, double defaultWidth, bool slice = false) {
        double minX = double.PositiveInfinity, minY = double.PositiveInfinity;
        double maxX = double.NegativeInfinity, maxY = double.NegativeInfinity;
        foreach (OfficePathCommand command in commands) {
            if (command.Kind == OfficePathCommandKind.Close) continue;
            Include(command.Point);
            if (command.Kind is OfficePathCommandKind.QuadraticBezierTo or OfficePathCommandKind.CubicBezierTo) Include(command.ControlPoint1);
            if (command.Kind == OfficePathCommandKind.CubicBezierTo) Include(command.ControlPoint2);
        }
        if (!(maxX > minX) || !(maxY > minY)) return;
        AddStyledPointShape(drawing, OfficeShape.Path(commands), minX, minY, color, pointStyle, defaultOutline, defaultWidth, slice: slice);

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
}
