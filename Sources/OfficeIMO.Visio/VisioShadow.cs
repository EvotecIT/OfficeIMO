using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

/// <summary>The shadow of a shape or connector, in the lengths of the printed page.</summary>
internal sealed class VisioShadow {
    private VisioShadow(OfficeColor color, double offsetX, double offsetY, double scale, double blur) {
        Color = color; OffsetX = offsetX; OffsetY = offsetY; Scale = scale; Blur = blur;
    }

    internal OfficeColor Color { get; }
    internal double OffsetX { get; }
    /// <summary>Distance the shadow moves up the page.</summary>
    internal double OffsetY { get; }
    /// <summary>Size relative to the shape, around the shape's pin.</summary>
    internal double Scale { get; }
    /// <summary>Distance over which the shadow fades out.</summary>
    internal double Blur { get; }

    /// <summary>The shadow a theme's effect style gives, with the shape's shadow color for the theme's placeholder.</summary>
    internal static VisioShadow? FromTheme(OfficeColor color, double distance, double degrees, double blur) {
        double radians = degrees * Math.PI / 180D;
        return color.A == 0 ? null : new VisioShadow(color, distance * Math.Cos(radians), -distance * Math.Sin(radians), 1D, blur);
    }

    /// <summary>Reads the shadow cells of an object, with the ones it inherits. Returns null when it casts none.</summary>
    internal static VisioShadow? Create(IReadOnlyDictionary<string, string> cells, VisioShadow? themed, IReadOnlyDictionary<string, string> page, bool isMember) {
        if (!cells.TryGetValue("ShdwPattern", out string? pattern) || pattern == "0" || pattern == VisioThemeResolver.Themed && themed == null) return null;
        // Such a shadow only shows while the shape is not part of a group.
        if (isMember && cells.TryGetValue("ShapeShdwShow", out string? show) && show == "1") return null;
        OfficeColor color = themed?.Color ?? OfficeColor.Black;
        if (cells.TryGetValue("ShdwForegnd", out string? foreground) && OfficeColor.TryParse(foreground, out OfficeColor own))
            color = OfficeColor.FromRgba(own.R, own.G, own.B, color.A);
        if (Number(cells, "ShdwForegndTrans") is double transparency && transparency >= 0D && transparency <= 1D)
            color = OfficeColor.FromRgba(color.R, color.G, color.B, (byte)Math.Round(255D * (1D - transparency)));
        // Type 0 takes the page's offset.
        bool ofPage = cells.TryGetValue("ShapeShdwType", out string? type) ? type == "0" : themed == null;
        double x = (ofPage ? Number(page, "ShdwOffsetX") : Number(cells, "ShapeShdwOffsetX")) ?? themed?.OffsetX ?? 0D;
        double y = (ofPage ? Number(page, "ShdwOffsetY") : Number(cells, "ShapeShdwOffsetY")) ?? themed?.OffsetY ?? 0D;
        double scale = (ofPage ? Number(page, "ShdwScaleFactor") : Number(cells, "ShapeShdwScaleFactor")) ?? 1D;
        double blur = Number(cells, "ShapeShdwBlur") ?? themed?.Blur ?? 0D;
        if (color.A == 0 || Math.Abs(x) > MaximumLength || Math.Abs(y) > MaximumLength) return null;
        return new VisioShadow(color, x, y, scale > 0D && scale <= 100D ? scale : 1D, Math.Max(0D, Math.Min(blur, MaximumBlur)));
    }

    private const double MaximumLength = 1000D;
    // Visio offers up to 100 points.
    private const double MaximumBlur = 100D / 72D;

    private static double? Number(IReadOnlyDictionary<string, string> cells, string name) =>
        cells.TryGetValue(name, out string? raw) && VisioShapeGeometry.TryParseLiteralWithoutShape(raw, out double value) ? value : null;

    /// <summary>Moves drawn points of the object to its shadow, with y pointing down.</summary>
    internal Func<(double X, double Y), OfficePoint> Place(Func<(double X, double Y), OfficePoint> map, OfficePoint pin, double physicalDensity) => point => {
        OfficePoint drawn = map(point);
        return new OfficePoint(pin.X + (drawn.X - pin.X) * Scale + OffsetX * physicalDensity,
            pin.Y + (drawn.Y - pin.Y) * Scale - OffsetY * physicalDensity);
    };
}

/// <summary>The outlines that cast a shadow: what the shape or connector fills and strokes.</summary>
internal sealed class VisioShadowOutlines {
    private VisioShadowOutlines(VisioShadow shadow, List<VisioShapeGeometryPath> filled, List<VisioShapeGeometryPath> stroked,
        List<VisioArrowOutline> arrows, double weight, int linePattern) {
        Shadow = shadow; Filled = filled; Stroked = stroked; Arrows = arrows; Weight = weight; LinePattern = linePattern;
    }

    internal VisioShadow Shadow { get; }
    internal List<VisioShapeGeometryPath> Filled { get; }
    internal List<VisioShapeGeometryPath> Stroked { get; }
    internal List<VisioArrowOutline> Arrows { get; }
    internal double Weight { get; }
    internal int LinePattern { get; }

    internal static VisioShadowOutlines? Create(VisioShape shape, double drawingToPhysical) {
        if (shape.Shadow == null) return null;
        // The outlines a shape takes from its master count where the shape itself is drawn, not again for its shadow.
        if (!VisioLineRendering.TryGetOutlines(shape, drawingToPhysical, new VisioInheritedGeometryBudget(), out List<VisioShapeGeometryPath> paths, out List<VisioArrowOutline> arrows, transparentLine: true)) {
            string kind = VisioShapeGeometry.ResolveRenderKind(shape);
            paths = new List<VisioShapeGeometryPath> { kind is "ellipse" or "circle"
                ? VisioShapeGeometry.CreateBuiltinEllipsePath(shape) : VisioShapeGeometry.GetBuiltinClosedGeometry(shape, kind) };
        }
        return Create(shape, paths, arrows);
    }

    /// <summary>The shadow of outlines that were already read, with the arrowheads of a transparent line.</summary>
    internal static VisioShadowOutlines? Create(VisioShape shape, List<VisioShapeGeometryPath> paths, List<VisioArrowOutline> arrows) =>
        // A fully transparent fill or line still casts its shadow.
        shape.Shadow == null ? null : Create(shape.Shadow, paths, arrows, shape.FillPattern != 0,
            shape.LinePattern != 0 && shape.HasLineWeight, shape.LineWeight, shape.LinePattern);

    internal static VisioShadowOutlines? Create(VisioConnector connector, List<VisioShapeGeometryPath> paths, List<VisioArrowOutline> arrows) =>
        connector.Shadow == null ? null : Create(connector.Shadow, paths, arrows, connector.LoadedFillPattern != 0,
            VisioConnectorGeometry.HasLine(connector), connector.LineWeight, connector.LinePattern);

    private static VisioShadowOutlines? Create(VisioShadow shadow, List<VisioShapeGeometryPath> paths, List<VisioArrowOutline> arrows,
        bool fills, bool strokes, double weight, int linePattern) {
        List<VisioShapeGeometryPath> filled = fills ? paths.FindAll(path => path.CanFill) : new List<VisioShapeGeometryPath>();
        List<VisioShapeGeometryPath> stroked = strokes ? paths.FindAll(path => !path.NoLine && path.Points.Count > 1) : new List<VisioShapeGeometryPath>();
        if (!strokes) arrows = new List<VisioArrowOutline>();
        // An arrowhead can cover the whole line.
        return filled.Count + stroked.Count + arrows.Count == 0 ? null : new VisioShadowOutlines(shadow, filled, stroked, arrows, weight, linePattern);
    }

    /// <summary>One silhouette of the outlines and arrowheads, blurred, in the coordinates <paramref name="place"/> gives.</summary>
    internal OfficeBlurredShapeEffect? Blur(Func<(double X, double Y), OfficePoint> place, VisioRenderProjection projection) {
        double radius = Shadow.Blur * projection.PhysicalDensity;
        if (!(radius > 0D)) return null;
        var parts = new List<(List<OfficePathCommand> Commands, double Stroke, double[]? Dashes)>();
        double weight = Math.Max(Weight * projection.PhysicalDensity, VisioLineRendering.HairlineWidth);
        Add(Filled, 0D, null);
        Add(Stroked, weight, VisioLineRendering.GetDashes(LinePattern, weight, roundCaps: true));
        foreach (VisioArrowOutline arrow in Arrows)
            Add(new[] { arrow.Path }, arrow.Filled ? 0D : Math.Max(arrow.StrokeWidth * projection.GeometryDensity, VisioLineRendering.HairlineWidth), null);
        if (parts.Count == 0) return null;

        OfficePoint[] points = parts.SelectMany(part => VisioDrawingProjection.CommandPoints(part.Commands)).ToArray();
        double left = points.Min(point => point.X), top = points.Min(point => point.Y);
        double width = Math.Max(1D, points.Max(point => point.X) - left), height = Math.Max(1D, points.Max(point => point.Y) - top);
        OfficeColor color = OfficeColor.FromRgb(Shadow.Color.R, Shadow.Color.G, Shadow.Color.B);
        return OfficeBlurredShapeEffect.CreateShadow(parts.Select(part => {
            OfficeShape shape = OfficeShape.Path(width, height, part.Commands.Select(command => command.Translate(left, top)));
            shape.FillRule = OfficeFillRule.EvenOdd;
            shape.FillColor = part.Stroke > 0D ? null : color;
            shape.StrokeColor = part.Stroke > 0D ? color : null;
            shape.StrokeWidth = part.Stroke;
            shape.StrokeLineCap = OfficeStrokeLineCap.Round;
            shape.StrokeLineJoin = OfficeStrokeLineJoin.Round;
            if (part.Dashes != null) shape.SetStrokeDashArray(part.Dashes);
            return shape;
        }).ToList(), new OfficeShadow(color, Shadow.Color.A / 255D, left, top, radius));

        void Add(IEnumerable<VisioShapeGeometryPath> paths, double stroke, double[]? dashes) {
            var commands = new List<OfficePathCommand>();
            foreach (VisioShapeGeometryPath path in paths)
                commands.AddRange(VisioDrawingProjection.CreateCommands(path, (x, y) => place((x, y)), path.IsClosed || stroke == 0D));
            if (commands.Count > 0) parts.Add((commands, stroke, dashes));
        }
    }
}
