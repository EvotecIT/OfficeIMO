using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private void AddBorderPaint(
        ICollection<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        double x,
        double y,
        double width,
        double height,
        HtmlResolvedBorderRadii radii,
        IElement source,
        string sourceDescription) {
        if (width <= 0.0001D || height <= 0.0001D) return;
        if (style.UnsupportedBorderPaint.Length > 0) {
            ReportStrokeFallback(
                _reportedBorderPaintFallbacks,
                HtmlRenderDiagnosticCodes.BorderPaintValueUnsupported,
                "A CSS border paint declaration used no-border fallback.",
                style.UnsupportedBorderPaint,
                source,
                sourceDescription,
                OfficeConversionLossKind.Omission);
            return;
        }
        AddBorderPaintCore(visuals, style, x, y, width, height, radii, sourceDescription);
    }

    /// <summary>Paints the common border scene for DOM boxes and generated page-margin boxes.</summary>
    private void AddBorderPaintCore(ICollection<HtmlRenderVisual> visuals, HtmlRenderBoxStyle style,
        double x, double y, double width, double height, HtmlResolvedBorderRadii radii, string sourceDescription) {
        if (width <= 0.0001D || height <= 0.0001D) return;
        if (!style.Borders.HasPaint) return;
        if (style.Borders.IsUniform) {
            HtmlRenderBorderSide border = style.Borders.Top;
            if (IsThreeDimensionalStroke(border.Style)) {
                AddBorderSidePaint(visuals, HtmlBorderEdge.Top, border, x, y, width, height, radii, sourceDescription, style.BorderInsets);
                AddBorderSidePaint(visuals, HtmlBorderEdge.Right, border, x, y, width, height, radii, sourceDescription, style.BorderInsets);
                AddBorderSidePaint(visuals, HtmlBorderEdge.Bottom, border, x, y, width, height, radii, sourceDescription, style.BorderInsets);
                AddBorderSidePaint(visuals, HtmlBorderEdge.Left, border, x, y, width, height, radii, sourceDescription, style.BorderInsets);
                return;
            }
            if (border.Style == "double") {
                double strokeWidth = Math.Max(0.01D, border.Width / 3D);
                AddBoxBorderStrokeVisual(visuals, x, y, width, height, radii, border.Color, strokeWidth, "solid", border.Width / 6D, sourceDescription + ":border-outer");
                AddBoxBorderStrokeVisual(visuals, x, y, width, height, radii, border.Color, strokeWidth, "solid", border.Width * 5D / 6D, sourceDescription + ":border-inner");
                return;
            }
            AddBoxBorderStrokeVisual(visuals, x, y, width, height, radii, border.Color, border.Width, border.Style, border.Width / 2D, sourceDescription);
            return;
        }

        if (TryAddMiteredBorderPaint(visuals, style.Borders, x, y, width, height, radii, sourceDescription)) return;
        AddBorderSidePaint(visuals, HtmlBorderEdge.Top, style.Borders.Top, x, y, width, height, radii, sourceDescription, style.BorderInsets);
        AddBorderSidePaint(visuals, HtmlBorderEdge.Right, style.Borders.Right, x, y, width, height, radii, sourceDescription, style.BorderInsets);
        AddBorderSidePaint(visuals, HtmlBorderEdge.Bottom, style.Borders.Bottom, x, y, width, height, radii, sourceDescription, style.BorderInsets);
        AddBorderSidePaint(visuals, HtmlBorderEdge.Left, style.Borders.Left, x, y, width, height, radii, sourceDescription, style.BorderInsets);
    }

    /// <summary>
    /// Cuts solid sides diagonally where they meet a transparent side. The shape is visible then,
    /// and pages draw arrows and carets with it.
    /// </summary>
    private static bool TryAddMiteredBorderPaint(ICollection<HtmlRenderVisual> visuals, HtmlRenderBorderEdges borders,
        double x, double y, double width, double height, HtmlResolvedBorderRadii radii, string sourceDescription) {
        HtmlRenderBorderSide[] sides = { borders.Top, borders.Right, borders.Bottom, borders.Left };
        if (!radii.IsZero || !sides.Any(side => side.ParticipatesInLayout && !side.IsPainted)
            || sides.Any(side => side.IsPainted && side.Style != "solid")) return false;
        double top = borders.Top.LayoutWidth, right = borders.Right.LayoutWidth;
        double bottom = borders.Bottom.LayoutWidth, left = borders.Left.LayoutWidth;
        OfficePoint[] outer = { new(0D, 0D), new(width, 0D), new(width, height), new(0D, height) };
        OfficePoint[] inner = { new(left, top), new(width - right, top), new(width - right, height - bottom), new(left, height - bottom) };
        for (int index = 0; index < sides.Length; index++) {
            if (!sides[index].IsPainted) continue;
            int next = (index + 1) % sides.Length;
            OfficePoint[] points = { outer[index], outer[next], inner[next], inner[index] };
            double originX = points.Min(point => point.X), originY = points.Min(point => point.Y);
            var shape = OfficeShape.Polygon(points.Select(point => new OfficePoint(point.X - originX, point.Y - originY)));
            shape.FillColor = sides[index].Color;
            shape.StrokeWidth = 0D;
            visuals.Add(new HtmlRenderShape(shape, x + originX, y + originY, visuals.Count, source: sourceDescription));
        }
        return true;
    }

    private void AddOutlinePaint(
        ICollection<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        double x,
        double y,
        double width,
        double height,
        HtmlResolvedBorderRadii radii,
        IElement source,
        string sourceDescription) {
        int start = visuals.Count;
        AddOutlinePaintCore(visuals, style, x, y, width, height, radii, source, sourceDescription);
        foreach (HtmlRenderVisual visual in visuals.Skip(start)) visual.PaintPhase = HtmlRenderPaintPhase.Outline;
    }

    private void AddOutlinePaintCore(
        ICollection<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        double x,
        double y,
        double width,
        double height,
        HtmlResolvedBorderRadii radii,
        IElement source,
        string sourceDescription) {
        if (style.UnsupportedOutlinePaint.Length > 0) {
            ReportStrokeFallback(
                _reportedOutlinePaintFallbacks,
                HtmlRenderDiagnosticCodes.OutlinePaintValueUnsupported,
                "A CSS outline paint declaration was omitted.",
                style.UnsupportedOutlinePaint,
                source,
                sourceDescription,
                OfficeConversionLossKind.Omission);
            return;
        }
        if (style.OutlineWidth <= 0D || style.OutlineStyle == "none" || style.OutlineStyle == "hidden") return;
        if (IsThreeDimensionalStroke(style.OutlineStyle)) {
            double expansion = style.OutlineOffset + style.OutlineWidth / 2D;
            double outlineWidth = width + expansion * 2D;
            double outlineHeight = height + expansion * 2D;
            if (outlineWidth <= 0.01D || outlineHeight <= 0.01D) return;
            var outlineSide = new HtmlRenderBorderSide(style.OutlineWidth, style.OutlineStyle, style.OutlineColor);
            HtmlResolvedBorderRadii outlineRadii = radii.Expand(expansion, outlineWidth, outlineHeight);
            AddBorderSidePaint(visuals, HtmlBorderEdge.Top, outlineSide, x - expansion, y - expansion, outlineWidth, outlineHeight, outlineRadii, sourceDescription + ":outline");
            AddBorderSidePaint(visuals, HtmlBorderEdge.Right, outlineSide, x - expansion, y - expansion, outlineWidth, outlineHeight, outlineRadii, sourceDescription + ":outline");
            AddBorderSidePaint(visuals, HtmlBorderEdge.Bottom, outlineSide, x - expansion, y - expansion, outlineWidth, outlineHeight, outlineRadii, sourceDescription + ":outline");
            AddBorderSidePaint(visuals, HtmlBorderEdge.Left, outlineSide, x - expansion, y - expansion, outlineWidth, outlineHeight, outlineRadii, sourceDescription + ":outline");
            return;
        }
        if (style.OutlineStyle == "double") {
            double strokeWidth = Math.Max(0.01D, style.OutlineWidth / 3D);
            AddExpandedStrokeVisual(visuals, x, y, width, height, radii, style.OutlineColor, strokeWidth, "solid", style.OutlineOffset + style.OutlineWidth / 6D, sourceDescription + ":outline-inner");
            AddExpandedStrokeVisual(visuals, x, y, width, height, radii, style.OutlineColor, strokeWidth, "solid", style.OutlineOffset + style.OutlineWidth * 5D / 6D, sourceDescription + ":outline-outer");
            return;
        }
        AddExpandedStrokeVisual(
            visuals,
            x,
            y,
            width,
            height,
            radii,
            style.OutlineColor,
            style.OutlineWidth,
            style.OutlineStyle,
            style.OutlineOffset + style.OutlineWidth / 2D,
            sourceDescription + ":outline");
    }

    private void ReportStrokeFallback(
        ISet<string> reported,
        string code,
        string message,
        string detail,
        IElement source,
        string sourceDescription,
        OfficeConversionLossKind lossKind) {
        if (!reported.Add(sourceDescription)) return;
        _diagnostics.Add(
            ComponentName,
            code,
            message,
            OfficeDiagnosticSeverity.Warning,
            HtmlRenderStyleResolver.DescribeSource(source),
            detail,
            lossKind);
    }

    /// <summary>
    /// Paints a uniform CSS border on an inset centerline while preserving the
    /// original rounded outer contour, including when the border exceeds a radius.
    /// </summary>
    private void AddBoxBorderStrokeVisual(
        ICollection<HtmlRenderVisual> visuals,
        double x,
        double y,
        double width,
        double height,
        HtmlResolvedBorderRadii radii,
        OfficeColor color,
        double strokeWidth,
        string style,
        double inset,
        string source) {
        double innerWidth = width - inset * 2D;
        double innerHeight = height - inset * 2D;
        if (innerWidth <= 0.01D || innerHeight <= 0.01D) return;
        var key = new BoxShapeKey(BoxShapeKind.Border, width, height, color, strokeWidth, style, inset);
        if (SharesBoxShape(radii) && _boxShapes.TryGetValue(key, out OfficeShape? shared)) {
            visuals.Add(HtmlRenderShape.CreateShared(shared, x, y, visuals.Count, source));
            return;
        }
        if (StrokesShapedContour(radii, style, strokeWidth, inset)) {
            inset = 0D;
            innerWidth = width;
            innerHeight = height;
            strokeWidth *= 2D;
        }
        HtmlResolvedBorderRadii innerRadii = radii.Inset(inset, inset, inset, inset, innerWidth, innerHeight);
        IReadOnlyList<OfficePathCommand> commands = innerRadii.IsZero
            ? new[] {
                OfficePathCommand.MoveTo(0D, 0D),
                OfficePathCommand.LineTo(innerWidth, 0D),
                OfficePathCommand.LineTo(innerWidth, innerHeight),
                OfficePathCommand.LineTo(0D, innerHeight),
                OfficePathCommand.Close()
            }
            : innerRadii.CreatePathCommands(innerWidth, innerHeight);
        OfficeShape shape = OfficeShape.Path(width, height, commands.Select(command => command.Translate(-inset, -inset)));
        shape.FillColor = null;
        shape.StrokeColor = color;
        shape.StrokeWidth = strokeWidth;
        ApplyStrokeDashStyle(shape, style);
        shape.StrokeLineJoin = OfficeStrokeLineJoin.Miter;
        shape.ClipPath = CreateBoxClipPath(width, height, radii);
        if (SharesBoxShape(radii)) KeepBoxShape(key, shape);
        visuals.Add(HtmlRenderShape.CreateShared(shape, x, y, visuals.Count, source));
    }

    private static void AddExpandedStrokeVisual(
        ICollection<HtmlRenderVisual> visuals,
        double x,
        double y,
        double width,
        double height,
        HtmlResolvedBorderRadii radii,
        OfficeColor color,
        double strokeWidth,
        string style,
        double expansion,
        string source) {
        double targetWidth = width + expansion * 2D;
        double targetHeight = height + expansion * 2D;
        if (targetWidth <= 0.01D || targetHeight <= 0.01D) return;
        OfficeShape shape = CreateBoxShape(targetWidth, targetHeight, radii.Expand(expansion, targetWidth, targetHeight));
        shape.FillColor = null;
        shape.StrokeColor = color;
        shape.StrokeWidth = strokeWidth;
        ApplyStrokeDashStyle(shape, style);
        shape.StrokeLineJoin = OfficeStrokeLineJoin.Miter;
        visuals.Add(new HtmlRenderShape(shape, x - expansion, y - expansion, visuals.Count, source: source));
    }

    private void AddBorderSidePaint(
        ICollection<HtmlRenderVisual> visuals,
        HtmlBorderEdge edge,
        HtmlRenderBorderSide border,
        double x,
        double y,
        double width,
        double height,
        HtmlResolvedBorderRadii radii,
        string source,
        HtmlRenderBorderInsets? boxBorderInsets = null) {
        if (!border.IsPainted) return;
        string edgeSource = source + ":border-" + edge.ToString().ToLowerInvariant();
        if (IsThreeDimensionalStroke(border.Style)) {
            AddThreeDimensionalBorderSidePaint(visuals, edge, border, x, y, width, height, radii, edgeSource, boxBorderInsets);
            return;
        }
        if (border.Style != "double") {
            AddBorderSideStroke(visuals, edge, border.Color, border.Width, border.Style, x, y, width, height, radii, edgeSource, boxBorderInsets, 0.5D);
            return;
        }

        double strokeWidth = Math.Max(0.01D, border.Width / 3D);
        AddBorderSideStroke(visuals, edge, border.Color, strokeWidth, "solid", x, y, width, height, radii, edgeSource + "-outer", boxBorderInsets, 1D / 6D);
        if (boxBorderInsets.HasValue) {
            AddBorderSideStroke(visuals, edge, border.Color, strokeWidth, "solid", x, y, width, height, radii, edgeSource + "-inner", boxBorderInsets, 5D / 6D);
            return;
        }
        double inset = border.Width * 2D / 3D;
        double innerWidth = width - inset * 2D;
        double innerHeight = height - inset * 2D;
        if (innerWidth <= 0.01D || innerHeight <= 0.01D) return;
        HtmlResolvedBorderRadii innerRadii = radii.Inset(inset, inset, inset, inset, innerWidth, innerHeight);
        AddBorderSideStroke(visuals, edge, border.Color, strokeWidth, "solid", x + inset, y + inset, innerWidth, innerHeight, innerRadii, edgeSource + "-inner");
    }

    private void AddThreeDimensionalBorderSidePaint(
        ICollection<HtmlRenderVisual> visuals,
        HtmlBorderEdge edge,
        HtmlRenderBorderSide border,
        double x,
        double y,
        double width,
        double height,
        HtmlResolvedBorderRadii radii,
        string source,
        HtmlRenderBorderInsets? boxBorderInsets = null) {
        if (border.Style == "inset" || border.Style == "outset") {
            AddBorderSideStroke(
                visuals, edge, ResolveThreeDimensionalColor(border.Color, border.Style, edge, inner: false),
                border.Width, "solid", x, y, width, height, radii, source, boxBorderInsets, 0.5D);
            return;
        }

        double strokeWidth = Math.Max(0.01D, border.Width / 2D);
        AddBorderSideStroke(
            visuals, edge, ResolveThreeDimensionalColor(border.Color, border.Style, edge, inner: false),
            strokeWidth, "solid", x, y, width, height, radii, source + "-outer", boxBorderInsets, 0.25D);
        if (boxBorderInsets.HasValue) {
            AddBorderSideStroke(
                visuals, edge, ResolveThreeDimensionalColor(border.Color, border.Style, edge, inner: true),
                strokeWidth, "solid", x, y, width, height, radii, source + "-inner", boxBorderInsets, 0.75D);
            return;
        }
        double inset = border.Width / 2D;
        double innerWidth = width - inset * 2D;
        double innerHeight = height - inset * 2D;
        if (innerWidth <= 0.01D || innerHeight <= 0.01D) return;
        HtmlResolvedBorderRadii innerRadii = radii.Inset(inset, inset, inset, inset, innerWidth, innerHeight);
        AddBorderSideStroke(
            visuals, edge, ResolveThreeDimensionalColor(border.Color, border.Style, edge, inner: true),
            strokeWidth, "solid", x + inset, y + inset, innerWidth, innerHeight, innerRadii, source + "-inner");
    }

    private static OfficeColor ResolveThreeDimensionalColor(
        OfficeColor color,
        string style,
        HtmlBorderEdge edge,
        bool inner) {
        bool leadingEdge = edge == HtmlBorderEdge.Top || edge == HtmlBorderEdge.Left;
        bool dark = style switch {
            "inset" => leadingEdge,
            "outset" => !leadingEdge,
            "groove" => inner ? !leadingEdge : leadingEdge,
            _ => inner ? leadingEdge : !leadingEdge
        };
        return dark ? OfficeColorTransforms.Shade(color, 0.55D) : OfficeColorTransforms.Tint(color, 0.55D);
    }

    private static bool IsThreeDimensionalStroke(string style) =>
        style == "groove" || style == "ridge" || style == "inset" || style == "outset";

    private void AddBorderSideStroke(
        ICollection<HtmlRenderVisual> visuals,
        HtmlBorderEdge edge,
        OfficeColor color,
        double strokeWidth,
        string style,
        double x,
        double y,
        double width,
        double height,
        HtmlResolvedBorderRadii radii,
        string source,
        HtmlRenderBorderInsets? boxBorderInsets = null,
        double insetFraction = 0D) {
        OfficeShape? shape;
        bool shares = SharesBoxShape(radii);
        HtmlRenderBorderInsets keyInsets = boxBorderInsets.GetValueOrDefault();
        var key = new BoxShapeKey(boxBorderInsets.HasValue ? BoxShapeKind.BoxSide : BoxShapeKind.Side, width, height, color, strokeWidth, style,
            insetFraction, edge, keyInsets.Left, keyInsets.Top, keyInsets.Right, keyInsets.Bottom);
        if (shares && _boxShapes.TryGetValue(key, out shape)) {
            visuals.Add(HtmlRenderShape.CreateShared(shape, x, y, visuals.Count, source));
            return;
        }
        if (boxBorderInsets.HasValue) {
            if (StrokesShapedContour(radii, style, strokeWidth, strokeWidth * insetFraction)) {
                insetFraction = 0D;
                strokeWidth *= 2D;
            }
            // CSS borders occupy the border box. Stroke paths run through each band's
            // center; unrelated edges with no border leave their axis unchanged.
            HtmlRenderBorderInsets insets = boxBorderInsets.Value;
            double left = insets.Left * insetFraction;
            double top = insets.Top * insetFraction;
            double right = insets.Right * insetFraction;
            double bottom = insets.Bottom * insetFraction;
            double innerWidth = width - left - right;
            double innerHeight = height - top - bottom;
            if (innerWidth <= 0.01D || innerHeight <= 0.01D) return;
            HtmlResolvedBorderRadii innerRadii = radii.Inset(left, top, right, bottom, innerWidth, innerHeight);
            IReadOnlyList<OfficePathCommand> commands = CreateBorderSidePath(edge, innerWidth, innerHeight, innerRadii);
            shape = OfficeShape.Path(width, height, commands.Select(command => command.Translate(-left, -top)));
            // Unequal adjacent widths can extend a rounded stroke beyond its outer
            // contour. The CSS box clip contains that paint without clipping outlines.
            shape.ClipPath = CreateBoxClipPath(width, height, radii);
        } else {
            shape = OfficeShape.Path(CreateBorderSidePath(edge, width, height, radii.Normalize(width, height)));
        }
        shape.FillColor = null;
        shape.StrokeColor = color;
        shape.StrokeWidth = strokeWidth;
        ApplyStrokeDashStyle(shape, style);
        if (shares) KeepBoxShape(key, shape);
        visuals.Add(HtmlRenderShape.CreateShared(shape, x, y, visuals.Count, source));
    }

    private static IReadOnlyList<OfficePathCommand> CreateBorderSidePath(
        HtmlBorderEdge edge,
        double width,
        double height,
        HtmlResolvedBorderRadii radii) {
        if (radii.HasCornerShapes) return CreateShapedBorderSidePath(edge, width, height, radii);
        const double kappa = 0.5522847498307936D;
        SplitCubic(new CubicSegment(
            new OfficePoint(0D, radii.TopLeftY),
            new OfficePoint(0D, radii.TopLeftY * (1D - kappa)),
            new OfficePoint(radii.TopLeftX * (1D - kappa), 0D),
            new OfficePoint(radii.TopLeftX, 0D)), out CubicSegment topLeftFirst, out CubicSegment topLeftSecond);
        SplitCubic(new CubicSegment(
            new OfficePoint(width - radii.TopRightX, 0D),
            new OfficePoint(width - radii.TopRightX * (1D - kappa), 0D),
            new OfficePoint(width, radii.TopRightY * (1D - kappa)),
            new OfficePoint(width, radii.TopRightY)), out CubicSegment topRightFirst, out CubicSegment topRightSecond);
        SplitCubic(new CubicSegment(
            new OfficePoint(width, height - radii.BottomRightY),
            new OfficePoint(width, height - radii.BottomRightY * (1D - kappa)),
            new OfficePoint(width - radii.BottomRightX * (1D - kappa), height),
            new OfficePoint(width - radii.BottomRightX, height)), out CubicSegment bottomRightFirst, out CubicSegment bottomRightSecond);
        SplitCubic(new CubicSegment(
            new OfficePoint(radii.BottomLeftX, height),
            new OfficePoint(radii.BottomLeftX * (1D - kappa), height),
            new OfficePoint(0D, height - radii.BottomLeftY * (1D - kappa)),
            new OfficePoint(0D, height - radii.BottomLeftY)), out CubicSegment bottomLeftFirst, out CubicSegment bottomLeftSecond);

        var commands = new List<OfficePathCommand> {
            OfficePathCommand.MoveTo(0D, 0D),
            OfficePathCommand.MoveTo(width, height)
        };
        switch (edge) {
            case HtmlBorderEdge.Top:
                AppendSide(commands, topLeftSecond, topRightFirst);
                break;
            case HtmlBorderEdge.Right:
                AppendSide(commands, topRightSecond, bottomRightFirst);
                break;
            case HtmlBorderEdge.Bottom:
                AppendSide(commands, bottomRightSecond, bottomLeftFirst);
                break;
            default:
                AppendSide(commands, bottomLeftSecond, topLeftFirst);
                break;
        }
        return commands;
    }

    /// <summary>
    /// Whether a solid border follows a shaped corner best as twice its width along the outer contour, where the box clip
    /// removes the outer half: a bevel, scoop or notch then keeps the border width all the way around.
    /// </summary>
    private static bool StrokesShapedContour(HtmlResolvedBorderRadii radii, string style, double strokeWidth, double inset) =>
        radii.HasCornerShapes && style == "solid" && Math.Abs(inset - strokeWidth / 2D) <= 0.0001D;

    private static List<OfficePathCommand> CreateShapedBorderSidePath(HtmlBorderEdge edge, double width, double height, HtmlResolvedBorderRadii radii) {
        int first = (int)edge;
        OfficePoint[] start = radii.CreateCorner(first, width, height), end = radii.CreateCorner((first + 1) % 4, width, height);
        var commands = new List<OfficePathCommand> { OfficePathCommand.MoveTo(0D, 0D), OfficePathCommand.MoveTo(width, height) };
        for (int index = start.Length / 2; index < start.Length; index++)
            commands.Add(index == start.Length / 2 ? OfficePathCommand.MoveTo(start[index].X, start[index].Y) : OfficePathCommand.LineTo(start[index].X, start[index].Y));
        for (int index = 0; index <= end.Length / 2; index++) commands.Add(OfficePathCommand.LineTo(end[index].X, end[index].Y));
        return commands;
    }

    private static void AppendSide(ICollection<OfficePathCommand> commands, CubicSegment first, CubicSegment second) {
        commands.Add(OfficePathCommand.MoveTo(first.Start.X, first.Start.Y));
        commands.Add(OfficePathCommand.CubicBezierTo(first.Control1.X, first.Control1.Y, first.Control2.X, first.Control2.Y, first.End.X, first.End.Y));
        commands.Add(OfficePathCommand.LineTo(second.Start.X, second.Start.Y));
        commands.Add(OfficePathCommand.CubicBezierTo(second.Control1.X, second.Control1.Y, second.Control2.X, second.Control2.Y, second.End.X, second.End.Y));
    }

    private static void SplitCubic(CubicSegment source, out CubicSegment first, out CubicSegment second) {
        OfficePoint p01 = Midpoint(source.Start, source.Control1);
        OfficePoint p12 = Midpoint(source.Control1, source.Control2);
        OfficePoint p23 = Midpoint(source.Control2, source.End);
        OfficePoint p012 = Midpoint(p01, p12);
        OfficePoint p123 = Midpoint(p12, p23);
        OfficePoint midpoint = Midpoint(p012, p123);
        first = new CubicSegment(source.Start, p01, p012, midpoint);
        second = new CubicSegment(midpoint, p123, p23, source.End);
    }

    private static OfficePoint Midpoint(OfficePoint left, OfficePoint right) =>
        new OfficePoint((left.X + right.X) / 2D, (left.Y + right.Y) / 2D);

    private static void ApplyStrokeDashStyle(OfficeShape shape, string style) {
        shape.StrokeDashStyle = MapStrokeDashStyle(style);
        if (style != "dotted" || shape.StrokeWidth <= 0D) return;
        // CSS dots are as long as the border is wide, with equal gaps. Browsers draw thin ones square and wider ones round.
        double width = shape.StrokeWidth;
        if (width < 3D) {
            shape.SetStrokeDashArray(new[] { width, width });
            shape.StrokeLineCap = OfficeStrokeLineCap.Butt;
        } else {
            // Round caps turn a short dash into a dot. A dash much shorter than a pixel would not survive rasterizing.
            shape.SetStrokeDashArray(new[] { width * 0.1D, width * 1.9D });
            shape.StrokeLineCap = OfficeStrokeLineCap.Round;
        }
    }

    private static OfficeStrokeDashStyle MapStrokeDashStyle(string style) => style switch {
        "dashed" => OfficeStrokeDashStyle.Dash,
        "dotted" => OfficeStrokeDashStyle.Dot,
        _ => OfficeStrokeDashStyle.Solid
    };

    private enum HtmlBorderEdge {
        Top,
        Right,
        Bottom,
        Left
    }

    private readonly struct CubicSegment {
        internal CubicSegment(OfficePoint start, OfficePoint control1, OfficePoint control2, OfficePoint end) {
            Start = start;
            Control1 = control1;
            Control2 = control2;
            End = end;
        }

        internal OfficePoint Start { get; }
        internal OfficePoint Control1 { get; }
        internal OfficePoint Control2 { get; }
        internal OfficePoint End { get; }
    }
}
