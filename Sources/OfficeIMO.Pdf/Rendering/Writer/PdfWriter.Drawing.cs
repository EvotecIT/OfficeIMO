namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static void DrawRowFill(StringBuilder sb, global::OfficeIMO.OfficeColor color, double x, double y, double w, double h, bool artifact = false, PaintGrid? grid = null) {
        grid?.Align(ref x, ref y, ref w, ref h);
        AppendArtifactBegin(sb, artifact);
        new ContentStreamBuilder(sb)
            .SaveState()
            .FillColor(color)
            .Rectangle(x, y, w, h)
            .FillPath()
            .RestoreState();
        AppendArtifactEnd(sb, artifact);
    }

    private static void DrawRowRect(StringBuilder sb, global::OfficeIMO.OfficeColor color, double widthStroke, double x, double y, double w, double h, bool artifact = false, PaintGrid? grid = null) {
        if (grid != null) {
            grid.Value.FillFrame(sb, color, widthStroke, x, y, w, h, artifact);
            return;
        }
        AppendArtifactBegin(sb, artifact);
        new ContentStreamBuilder(sb)
            .SaveState()
            .StrokeColor(color)
            .LineWidth(widthStroke)
            .Rectangle(x, y, w, h)
            .StrokePath()
            .RestoreState();
        AppendArtifactEnd(sb, artifact);
    }

    private static bool DrawPanelBorder(StringBuilder sb, PdfPanelStyle style, double x, double y, double w, double h, bool artifact = false,
        bool drawTop = true, bool drawBottom = true, PaintGrid? grid = null) {
        double radius = style.CornerRadius.ToPoints();
        if (!style.HasSideBorders && drawTop && drawBottom) {
            if (style.BorderColor.HasValue && style.BorderWidth.ToPoints() > 0) {
                DrawRoundedRowRect(sb, style.BorderColor.Value, style.BorderWidth.ToPoints(), x, y, w, h, radius, true, true, true, true, artifact, grid: grid);
                return true;
            }

            return false;
        }

        PdfPanelBorder? top = drawTop ? ResolvePanelSideBorder(style.TopBorderSnapshot, style) : null;
        PdfPanelBorder? right = ResolvePanelSideBorder(style.RightBorderSnapshot, style);
        PdfPanelBorder? bottom = drawBottom ? ResolvePanelSideBorder(style.BottomBorderSnapshot, style) : null;
        PdfPanelBorder? left = ResolvePanelSideBorder(style.LeftBorderSnapshot, style);
        double leftOutset = IsRenderablePanelBorderSide(left) ? left!.Offset.ToPoints() : style.OpenSideOutset;
        double rightOutset = IsRenderablePanelBorderSide(right) ? right!.Offset.ToPoints() : style.OpenSideOutset;
        x -= leftOutset;
        y -= IsRenderablePanelBorderSide(bottom) ? bottom!.Offset.ToPoints() : 0D;
        w += leftOutset + rightOutset;
        h += (IsRenderablePanelBorderSide(top) ? top!.Offset.ToPoints() : 0D) + (IsRenderablePanelBorderSide(bottom) ? bottom!.Offset.ToPoints() : 0D);
        if (w <= 0D || h <= 0D) throw new ArgumentException("Panel border offsets must leave positive border dimensions.");
        double x2 = x + w;
        double y2 = y + h;

        // Rounded box: draw each side as a rounded-rectangle stroke clipped to that side and its two
        // corners, so the sides meet at the corner tangents and share the box's rounded corners (the CSS
        // border-radius behaviour). Square boxes keep the straight per-side strokes.
        if (radius > 0) {
            // Panel side borders are standalone (no thin border underneath), so each sits centred on the
            // path (outerBorderWidth == its own width -> no inset).
            bool drawnRounded = false;
            DrawSide(top, RoundedRectSide.Top, left, right);
            DrawSide(right, RoundedRectSide.Right, top, bottom);
            DrawSide(bottom, RoundedRectSide.Bottom, left, right);
            DrawSide(left, RoundedRectSide.Left, top, bottom);
            return drawnRounded;

            void DrawSide(PdfPanelBorder? border, RoundedRectSide side, PdfPanelBorder? start, PdfPanelBorder? end) {
                if (!IsRenderablePanelBorderSide(border)) return;
                DrawRoundedCellBorderSide(sb, ToCellSide(border)!, border!.Width.ToPoints(), side, x, y, w, h, radius, drawTop, drawTop, drawBottom, drawBottom, ToCellSide(start), ToCellSide(end), artifact);
                drawnRounded = true;
            }

            static PdfCellBorderSide? ToCellSide(PdfPanelBorder? border) => !IsRenderablePanelBorderSide(border) ? null
                : new PdfCellBorderSide { Color = border!.Color, Width = border.Width, DashStyle = border.DashStyle, LineStyle = border.LineStyle, CenteredPair = true };
        }

        bool drawn = false;
        drawn |= DrawPanelHBorder(sb, top, x, x2, y2, 1D, left, right, artifact, grid);
        drawn |= DrawPanelVBorder(sb, right, x2, y2, y, 1D, top, bottom, artifact, grid);
        drawn |= DrawPanelHBorder(sb, bottom, x, x2, y, -1D, left, right, artifact, grid);
        drawn |= DrawPanelVBorder(sb, left, x, y2, y, -1D, top, bottom, artifact, grid);
        return drawn;
    }

    private static bool IsRenderablePanelBorderSide(PdfPanelBorder? side) =>
        side?.Color != null && side.Width.ToPoints() > 0;

    private static PdfPanelBorder? ResolvePanelSideBorder(PdfPanelBorder? sideBorder, PdfPanelStyle style) {
        if (sideBorder != null) {
            return sideBorder;
        }

        if (!style.BorderColor.HasValue || style.BorderWidth.ToPoints() <= 0) {
            return null;
        }

        return new PdfPanelBorder {
            Color = style.BorderColor.Value,
            Width = style.BorderWidth
        };
    }

    // outward is the direction away from the panel. The outer lines of two double sides meet at the outer corner, the inner ones at the inner.
    private static bool DrawPanelHBorder(StringBuilder sb, PdfPanelBorder? border, double x1, double x2, double y, double outward,
        PdfPanelBorder? left, PdfPanelBorder? right, bool artifact, PaintGrid? grid) {
        if (!IsRenderablePanelBorderSide(border)) return false;
        if (PaintsStrokes(border!, grid)) {
            DrawPanelStrokes(sb, border!, horizontal: true, y, outward, x1, x2, left, right, artifact, grid);
            return true;
        }
        double pair = border!.PairOffset;
        double leftPair = GetPanelPairOffset(left);
        double rightPair = GetPanelPairOffset(right);
        DrawStyledHLine(sb, border.Color!.Value, border.Width.ToPoints(), border.DashStyle, x1 - leftPair, x2 + rightPair, y + outward * pair, artifact, grid: grid);
        if (pair > 0D) DrawStyledHLine(sb, border.Color.Value, border.Width.ToPoints(), border.DashStyle, x1 + leftPair, x2 - rightPair, y - outward * pair, artifact, grid: grid);
        return true;
    }

    private static bool DrawPanelVBorder(StringBuilder sb, PdfPanelBorder? border, double x, double yTop, double yBottom, double outward,
        PdfPanelBorder? top, PdfPanelBorder? bottom, bool artifact, PaintGrid? grid) {
        if (!IsRenderablePanelBorderSide(border)) return false;
        if (PaintsStrokes(border!, grid)) {
            DrawPanelStrokes(sb, border!, horizontal: false, x, outward, yBottom, yTop, bottom, top, artifact, grid);
            return true;
        }
        double pair = border!.PairOffset;
        double topPair = GetPanelPairOffset(top);
        double bottomPair = GetPanelPairOffset(bottom);
        DrawStyledVLine(sb, border.Color!.Value, border.Width.ToPoints(), border.DashStyle, x + outward * pair, yTop + topPair, yBottom - bottomPair, artifact, grid: grid);
        if (pair > 0D) DrawStyledVLine(sb, border.Color.Value, border.Width.ToPoints(), border.DashStyle, x - outward * pair, yTop - topPair, yBottom + bottomPair, artifact, grid: grid);
        return true;
    }

    private static double GetPanelPairOffset(PdfPanelBorder? side) => IsRenderablePanelBorderSide(side) ? side!.PairOffset : 0D;

    private static void DrawRectangle(StringBuilder sb, global::OfficeIMO.OfficeColor? fillColor, global::OfficeIMO.OfficeColor? strokeColor, double strokeWidth, OfficeIMO.Drawing.OfficeStrokeDashStyle strokeDashStyle, OfficeIMO.Drawing.OfficeStrokeLineCap? strokeLineCap, OfficeIMO.Drawing.OfficeStrokeLineJoin? strokeLineJoin, double x, double y, double w, double h) {
        if (!fillColor.HasValue && (!strokeColor.HasValue || strokeWidth <= 0)) {
            return;
        }

        var content = new ContentStreamBuilder(sb)
            .SaveState();
        if (fillColor.HasValue) {
            content.FillColor(fillColor.Value);
        }

        bool stroke = strokeColor.HasValue && strokeWidth > 0;
        if (stroke) {
            content
                .StrokeColor(strokeColor!.Value)
                .LineWidth(strokeWidth);
            ApplyStrokeStyle(content, strokeDashStyle, strokeWidth, strokeLineCap, strokeLineJoin);
        }

        content.Rectangle(x, y, w, h);
        if (fillColor.HasValue && stroke) {
            content.FillStrokePath();
        } else if (fillColor.HasValue) {
            content.FillPath();
        } else {
            content.StrokePath();
        }

        content.RestoreState();
    }

    private static void DrawLine(StringBuilder sb, global::OfficeIMO.OfficeColor? strokeColor, double strokeWidth, OfficeIMO.Drawing.OfficeStrokeDashStyle strokeDashStyle, OfficeIMO.Drawing.OfficeStrokeLineCap? strokeLineCap, OfficeIMO.Drawing.OfficeStrokeLineJoin? strokeLineJoin, System.Collections.Generic.IReadOnlyList<OfficeIMO.Drawing.OfficePoint> points, double x, double y, double h) {
        if (points.Count != 2 || !strokeColor.HasValue || strokeWidth <= 0) {
            return;
        }

        ContentStreamBuilder.AppendGraphicsSave(sb);
        var content = new ContentStreamBuilder(sb)
            .StrokeColor(strokeColor.Value)
            .LineWidth(strokeWidth);
        ApplyStrokeStyle(content, strokeDashStyle, strokeWidth, strokeLineCap, strokeLineJoin);
        content
            .MoveTo(x + points[0].X, y + h - points[0].Y)
            .LineTo(x + points[1].X, y + h - points[1].Y)
            .StrokePath();
        ContentStreamBuilder.AppendGraphicsRestore(sb);
    }

    private static void DrawRoundedRectangle(StringBuilder sb, global::OfficeIMO.OfficeColor? fillColor, global::OfficeIMO.OfficeColor? strokeColor, double strokeWidth, OfficeIMO.Drawing.OfficeStrokeDashStyle strokeDashStyle, OfficeIMO.Drawing.OfficeStrokeLineCap? strokeLineCap, OfficeIMO.Drawing.OfficeStrokeLineJoin? strokeLineJoin, double x, double y, double w, double h, double cornerRadius) {
        if (cornerRadius <= 0) {
            DrawRectangle(sb, fillColor, strokeColor, strokeWidth, strokeDashStyle, strokeLineCap, strokeLineJoin, x, y, w, h);
            return;
        }

        if (!fillColor.HasValue && (!strokeColor.HasValue || strokeWidth <= 0)) {
            return;
        }

        var content = new ContentStreamBuilder(sb)
            .SaveState();
        if (fillColor.HasValue) {
            content.FillColor(fillColor.Value);
        }

        bool stroke = strokeColor.HasValue && strokeWidth > 0;
        if (stroke) {
            content
                .StrokeColor(strokeColor!.Value)
                .LineWidth(strokeWidth);
            ApplyStrokeStyle(content, strokeDashStyle, strokeWidth, strokeLineCap, strokeLineJoin);
        }

        AppendRoundedPath(content, x, y, w, h, cornerRadius);
        PaintPath(content, fillColor.HasValue, stroke, closePath: true);
        content.RestoreState();
    }

    private static void ResolveShadowGeometry(OfficeIMO.Drawing.OfficeShape shape, out bool hasFill, out bool hasStroke) {
        hasStroke = shape.Kind == OfficeIMO.Drawing.OfficeShapeKind.Line
            || shape.StrokeWidth > 0D && (shape.StrokeColor.HasValue || shape.StrokeGradient != null || shape.StrokeRadialGradient != null);
        hasFill = shape.Kind != OfficeIMO.Drawing.OfficeShapeKind.Line
            && (shape.FillColor.HasValue && PdfThemeColors.Literal(shape.FillColor.Value).A > 0 || shape.FillGradient != null || shape.FillRadialGradient != null);
        if (!hasFill && !hasStroke && shape.Kind != OfficeIMO.Drawing.OfficeShapeKind.Line) hasFill = true;
    }

    private static void DrawShapeShadowLayer(
        StringBuilder sb,
        OfficeIMO.Drawing.OfficeShape source,
        global::OfficeIMO.OfficeColor color,
        double x,
        double bottomY,
        double strokeWidth,
        bool hasFill,
        bool hasStroke) {
        OfficeIMO.Drawing.OfficeShape shape = source;
        if (source.Transform.HasValue || RequiresExactStrokeWriter(source)) {
            shape = source.Clone();
            shape.Transform ??= OfficeIMO.Drawing.OfficeTransform.Identity;
            shape.StrokeWidth = strokeWidth;
            shape.StrokeDashStyle = OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid;
            OfficeIMO.Drawing.OfficeShapeFluent.StrokeDashArray(shape, null);
            shape.ClipPath = null;
            DrawTransformedShape(sb, shape, hasFill ? color : (global::OfficeIMO.OfficeColor?)null, hasStroke ? color : (global::OfficeIMO.OfficeColor?)null, null, x, bottomY);
        } else if (shape.Kind == OfficeIMO.Drawing.OfficeShapeKind.Line) {
            DrawLine(sb, hasStroke ? color : (global::OfficeIMO.OfficeColor?)null, strokeWidth, OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid, shape.StrokeLineCap, shape.StrokeLineJoin, shape.Points, x, bottomY, shape.Height);
        } else if (shape.Kind == OfficeIMO.Drawing.OfficeShapeKind.RoundedRectangle) {
            DrawRoundedRectangle(sb, hasFill ? color : (global::OfficeIMO.OfficeColor?)null, hasStroke ? color : (global::OfficeIMO.OfficeColor?)null, strokeWidth, OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid, shape.StrokeLineCap, shape.StrokeLineJoin, x, bottomY, shape.Width, shape.Height, shape.CornerRadius);
        } else if (shape.Kind == OfficeIMO.Drawing.OfficeShapeKind.Rectangle) {
            DrawRectangle(sb, hasFill ? color : (global::OfficeIMO.OfficeColor?)null, hasStroke ? color : (global::OfficeIMO.OfficeColor?)null, strokeWidth, OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid, shape.StrokeLineCap, shape.StrokeLineJoin, x, bottomY, shape.Width, shape.Height);
        } else if (shape.Kind == OfficeIMO.Drawing.OfficeShapeKind.Ellipse) {
            DrawEllipse(sb, hasFill ? color : (global::OfficeIMO.OfficeColor?)null, hasStroke ? color : (global::OfficeIMO.OfficeColor?)null, strokeWidth, OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid, shape.StrokeLineCap, shape.StrokeLineJoin, x, bottomY, shape.Width, shape.Height);
        } else if (shape.Kind == OfficeIMO.Drawing.OfficeShapeKind.Polygon) {
            DrawPolygon(sb, hasFill ? color : (global::OfficeIMO.OfficeColor?)null, hasStroke ? color : (global::OfficeIMO.OfficeColor?)null, strokeWidth, OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid, shape.StrokeLineCap, shape.StrokeLineJoin, shape.Points, x, bottomY, shape.Height, shape.FillRule);
        } else if (shape.Kind == OfficeIMO.Drawing.OfficeShapeKind.Path) {
            DrawPath(sb, hasFill ? color : (global::OfficeIMO.OfficeColor?)null, hasStroke ? color : (global::OfficeIMO.OfficeColor?)null, strokeWidth, OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid, shape.StrokeLineCap, shape.StrokeLineJoin, shape.PathCommands, x, bottomY, shape.Height, shape.FillRule);
        }
    }

    private static void DrawEllipse(StringBuilder sb, global::OfficeIMO.OfficeColor? fillColor, global::OfficeIMO.OfficeColor? strokeColor, double strokeWidth, OfficeIMO.Drawing.OfficeStrokeDashStyle strokeDashStyle, OfficeIMO.Drawing.OfficeStrokeLineCap? strokeLineCap, OfficeIMO.Drawing.OfficeStrokeLineJoin? strokeLineJoin, double x, double y, double w, double h) {
        if (!fillColor.HasValue && (!strokeColor.HasValue || strokeWidth <= 0)) {
            return;
        }

        var content = new ContentStreamBuilder(sb)
            .SaveState();
        if (fillColor.HasValue) {
            content.FillColor(fillColor.Value);
        }

        bool stroke = strokeColor.HasValue && strokeWidth > 0;
        if (stroke) {
            content
                .StrokeColor(strokeColor!.Value)
                .LineWidth(strokeWidth);
            ApplyStrokeStyle(content, strokeDashStyle, strokeWidth, strokeLineCap, strokeLineJoin);
        }

        AppendEllipsePath(content, x, y, w, h);
        PaintPath(content, fillColor.HasValue, stroke, closePath: false);
        content.RestoreState();
    }

    private static void DrawPolygon(StringBuilder sb, global::OfficeIMO.OfficeColor? fillColor, global::OfficeIMO.OfficeColor? strokeColor, double strokeWidth, OfficeIMO.Drawing.OfficeStrokeDashStyle strokeDashStyle, OfficeIMO.Drawing.OfficeStrokeLineCap? strokeLineCap, OfficeIMO.Drawing.OfficeStrokeLineJoin? strokeLineJoin, System.Collections.Generic.IReadOnlyList<OfficeIMO.Drawing.OfficePoint> points, double x, double y, double h, OfficeIMO.Drawing.OfficeFillRule fillRule) {
        if (points.Count < 3 || (!fillColor.HasValue && (!strokeColor.HasValue || strokeWidth <= 0))) {
            return;
        }

        var content = new ContentStreamBuilder(sb)
            .SaveState();
        if (fillColor.HasValue) {
            content.FillColor(fillColor.Value);
        }

        bool stroke = strokeColor.HasValue && strokeWidth > 0;
        if (stroke) {
            content
                .StrokeColor(strokeColor!.Value)
                .LineWidth(strokeWidth);
            ApplyStrokeStyle(content, strokeDashStyle, strokeWidth, strokeLineCap, strokeLineJoin);
        }

        content.MoveTo(x + points[0].X, y + h - points[0].Y);
        for (int i = 1; i < points.Count; i++) {
            content.LineTo(x + points[i].X, y + h - points[i].Y);
        }

        PaintPath(content, fillColor.HasValue, stroke, closePath: true, fillRule: fillRule);
        content.RestoreState();
    }

    private static void DrawPath(StringBuilder sb, global::OfficeIMO.OfficeColor? fillColor, global::OfficeIMO.OfficeColor? strokeColor, double strokeWidth, OfficeIMO.Drawing.OfficeStrokeDashStyle strokeDashStyle, OfficeIMO.Drawing.OfficeStrokeLineCap? strokeLineCap, OfficeIMO.Drawing.OfficeStrokeLineJoin? strokeLineJoin, System.Collections.Generic.IReadOnlyList<OfficeIMO.Drawing.OfficePathCommand> commands, double x, double y, double h, OfficeIMO.Drawing.OfficeFillRule fillRule) {
        if (commands.Count == 0 || (!fillColor.HasValue && (!strokeColor.HasValue || strokeWidth <= 0))) {
            return;
        }

        var content = new ContentStreamBuilder(sb)
            .SaveState();
        if (fillColor.HasValue) {
            content.FillColor(fillColor.Value);
        }

        bool stroke = strokeColor.HasValue && strokeWidth > 0;
        if (stroke) {
            content
                .StrokeColor(strokeColor!.Value)
                .LineWidth(strokeWidth);
            ApplyStrokeStyle(content, strokeDashStyle, strokeWidth, strokeLineCap, strokeLineJoin);
        }

        AppendPathCommands(content, commands, x, y, h);
        PaintPath(content, fillColor.HasValue, stroke, closePath: false, fillRule: fillRule);
        content.RestoreState();
    }

    private static void AppendRoundedPath(ContentStreamBuilder content, double x, double y, double w, double h, double cornerRadius) {
        double r = Math.Min(cornerRadius, Math.Min(w, h) / 2D);
        double c = r * 0.5522847498307936;
        double x2 = x + w;
        double y2 = y + h;

        content
            .MoveTo(x + r, y)
            .LineTo(x2 - r, y)
            .CubicTo(x2 - r + c, y, x2, y + r - c, x2, y + r)
            .LineTo(x2, y2 - r)
            .CubicTo(x2, y2 - r + c, x2 - r + c, y2, x2 - r, y2)
            .LineTo(x + r, y2)
            .CubicTo(x + r - c, y2, x, y2 - r + c, x, y2 - r)
            .LineTo(x, y + r)
            .CubicTo(x, y + r - c, x + r - c, y, x + r, y);
    }

    private static void AppendEllipsePath(ContentStreamBuilder content, double x, double y, double w, double h) {
        double rx = w / 2;
        double ry = h / 2;
        double cx = x + rx;
        double cy = y + ry;
        const double kappa = 0.5522847498307936;
        double ox = rx * kappa;
        double oy = ry * kappa;

        content
            .MoveTo(cx + rx, cy)
            .CubicTo(cx + rx, cy + oy, cx + ox, cy + ry, cx, cy + ry)
            .CubicTo(cx - ox, cy + ry, cx - rx, cy + oy, cx - rx, cy)
            .CubicTo(cx - rx, cy - oy, cx - ox, cy - ry, cx, cy - ry)
            .CubicTo(cx + ox, cy - ry, cx + rx, cy - oy, cx + rx, cy);
    }

    private static void AppendPathCommands(ContentStreamBuilder content,
        System.Collections.Generic.IReadOnlyList<OfficeIMO.Drawing.OfficePathCommand> commands, double x, double y, double h) =>
        AppendPathCommandsCore(content, commands, x, y + h, -1);

    private static void AppendLocalPathCommands(ContentStreamBuilder content,
        System.Collections.Generic.IReadOnlyList<OfficeIMO.Drawing.OfficePathCommand> commands) =>
        AppendPathCommandsCore(content, commands, 0, 0, 1);

    private static void AppendPathCommandsCore(ContentStreamBuilder content,
        System.Collections.Generic.IReadOnlyList<OfficeIMO.Drawing.OfficePathCommand> commands, double x, double y, double yScale) {
        OfficeIMO.Drawing.OfficePoint current = default, start = default;
        bool hasCurrent = false, subpathHasDraw = false;
        for (int i = 0; i < commands.Count; i++) {
            var command = commands[i];
            switch (command.Kind) {
                case OfficeIMO.Drawing.OfficePathCommandKind.MoveTo:
                    if (i > 0) content.PathSeparator();
                    content.MoveTo(x + command.Point.X, y + yScale * command.Point.Y);
                    current = start = command.Point; hasCurrent = true; subpathHasDraw = false;
                    break;
                case OfficeIMO.Drawing.OfficePathCommandKind.LineTo:
                    content.LineTo(x + command.Point.X, y + yScale * command.Point.Y);
                    current = command.Point; subpathHasDraw = true;
                    break;
                case OfficeIMO.Drawing.OfficePathCommandKind.QuadraticBezierTo:
                    if (!hasCurrent) {
                        content.MoveTo(x + command.Point.X, y + yScale * command.Point.Y);
                        current = start = command.Point; hasCurrent = true;
                        break;
                    }
                    OfficeIMO.Drawing.OfficePoint first = ConvertQuadraticControlPoint(current, command.ControlPoint1);
                    OfficeIMO.Drawing.OfficePoint second = ConvertQuadraticControlPoint(command.Point, command.ControlPoint1);
                    content.CubicTo(x + first.X, y + yScale * first.Y, x + second.X, y + yScale * second.Y,
                        x + command.Point.X, y + yScale * command.Point.Y);
                    current = command.Point; subpathHasDraw = true;
                    break;
                case OfficeIMO.Drawing.OfficePathCommandKind.CubicBezierTo:
                    content.CubicTo(x + command.ControlPoint1.X, y + yScale * command.ControlPoint1.Y,
                        x + command.ControlPoint2.X, y + yScale * command.ControlPoint2.Y,
                        x + command.Point.X, y + yScale * command.Point.Y);
                    current = command.Point; subpathHasDraw = true;
                    break;
                case OfficeIMO.Drawing.OfficePathCommandKind.Close:
                    // A closed single-point PDF subpath paints a dot with round caps.
                    // Keep no-draw contours empty, preserving actual zero-length lines.
                    if (subpathHasDraw) content.ClosePath();
                    current = start; subpathHasDraw = false;
                    break;
            }
        }
    }

    private static OfficeIMO.Drawing.OfficePoint ConvertQuadraticControlPoint(OfficeIMO.Drawing.OfficePoint endpoint, OfficeIMO.Drawing.OfficePoint controlPoint) =>
        new OfficeIMO.Drawing.OfficePoint(
            endpoint.X + ((controlPoint.X - endpoint.X) * (2D / 3D)),
            endpoint.Y + ((controlPoint.Y - endpoint.Y) * (2D / 3D)));

    private static void PaintPath(ContentStreamBuilder content, bool fill, bool stroke, bool closePath, OfficeIMO.Drawing.OfficeFillRule fillRule = OfficeIMO.Drawing.OfficeFillRule.NonZero) {
        if (closePath) {
            content.ClosePath();
        }

        if (fill && stroke) {
            content.FillStrokePath(fillRule);
        } else if (fill) {
            content.FillPath(fillRule);
        } else if (stroke) {
            content.StrokePath();
        } else {
            content.EndPath();
        }
    }

    private static void DrawGradientShape(StringBuilder sb, OfficeIMO.Drawing.OfficeShape shape, string shadingName, double x, double y) {
        if (shape.Kind == OfficeIMO.Drawing.OfficeShapeKind.Line) {
            return;
        }

        new ContentStreamBuilder(sb)
            .SaveState();
        AppendShapeClipPath(sb, shape, x, y);
        var content = new ContentStreamBuilder(sb);
        if (shape.FillRadialGradient != null) {
            ApplyRadialGradientTransform(content, shape, x, y);
        }

        if (HasGradientAlpha(shape)) content.GraphicsState(GradientAlphaStateName(shadingName));
        PaintGradient(content, shape, shadingName);
        content.RestoreState();
    }

    private static void DrawTransformedShape(StringBuilder sb, OfficeIMO.Drawing.OfficeShape shape, global::OfficeIMO.OfficeColor? fillColor, global::OfficeIMO.OfficeColor? strokeColor, string? shadingName, double x, double y) {
        bool stroke = strokeColor.HasValue && shape.StrokeWidth > 0;
        bool gradient = !string.IsNullOrEmpty(shadingName) && shape.Kind != OfficeIMO.Drawing.OfficeShapeKind.Line;
        if (!shape.Transform.HasValue || (!fillColor.HasValue && !gradient && !stroke) || (shape.Kind == OfficeIMO.Drawing.OfficeShapeKind.Line && !stroke)) {
            return;
        }

        new ContentStreamBuilder(sb)
            .SaveState();
        ApplyLocalTransform(sb, shape.Transform.Value, x, y, shape.Height);
        if (shape.ClipPath != null) {
            AppendLocalClipPath(sb, shape.ClipPath);
        }

        if (gradient) {
            new ContentStreamBuilder(sb)
                .SaveState();
            AppendLocalShapeClipPath(sb, shape);
            var gradientContent = new ContentStreamBuilder(sb);
            if (shape.FillRadialGradient != null) {
                ApplyRadialGradientTransform(gradientContent, shape, 0D, 0D, localCoordinates: true);
            }

            if (HasGradientAlpha(shape)) gradientContent.GraphicsState(GradientAlphaStateName(shadingName!));
            PaintGradient(gradientContent, shape, shadingName!);
            gradientContent.RestoreState();
        }

        var content = new ContentStreamBuilder(sb);
        bool fill = fillColor.HasValue && !gradient;
        if (fill) {
            content.FillColor(fillColor.GetValueOrDefault());
        }

        if (stroke) {
            content
                .StrokeColor(strokeColor.GetValueOrDefault())
                .LineWidth(shape.StrokeHairline ? 0D : shape.StrokeWidth);
            ApplyStrokeStyle(content, shape);
        }

        switch (shape.Kind) {
            case OfficeIMO.Drawing.OfficeShapeKind.Line:
                if (shape.Points.Count == 2) {
                    content
                        .MoveTo(shape.Points[0].X, shape.Points[0].Y)
                        .LineTo(shape.Points[1].X, shape.Points[1].Y);
                }

                PaintPath(content, fill: false, stroke: true, closePath: false);
                break;
            case OfficeIMO.Drawing.OfficeShapeKind.RoundedRectangle:
                if (shape.CornerRadius <= 0) {
                    content.Rectangle(0, 0, shape.Width, shape.Height);
                    PaintPath(content, fill, stroke, closePath: false);
                } else {
                    AppendRoundedPath(content, 0, 0, shape.Width, shape.Height, shape.CornerRadius);
                    PaintPath(content, fill, stroke, closePath: true);
                }

                break;
            case OfficeIMO.Drawing.OfficeShapeKind.Rectangle:
                content.Rectangle(0, 0, shape.Width, shape.Height);
                PaintPath(content, fill, stroke, closePath: false);
                break;
            case OfficeIMO.Drawing.OfficeShapeKind.Ellipse:
                AppendEllipsePath(content, 0, 0, shape.Width, shape.Height);
                PaintPath(content, fill, stroke, closePath: false);
                break;
            case OfficeIMO.Drawing.OfficeShapeKind.Polygon:
                AppendLocalPathCommands(content, ConvertPolygonToPath(shape.Points));
                PaintPath(content, fill, stroke, closePath: true, fillRule: shape.FillRule);
                break;
            case OfficeIMO.Drawing.OfficeShapeKind.Path:
                AppendLocalPathCommands(content, shape.PathCommands);
                PaintPath(content, fill, stroke, closePath: false, fillRule: shape.FillRule);
                break;
        }

        content.RestoreState();
    }

    private static bool RequiresExactStrokeWriter(OfficeIMO.Drawing.OfficeShape shape) =>
        shape.StrokeHairline || shape.StrokeDashArray.Count > 0
        || Math.Abs(shape.StrokeDashOffset) > 0.000000000001D
        || shape.StrokeLineJoin == OfficeIMO.Drawing.OfficeStrokeLineJoin.Miter
        || Math.Abs(shape.StrokeMiterLimit - 4D) > 0.000000000001D;

    private static void AppendShapeClipPath(StringBuilder sb, OfficeIMO.Drawing.OfficeShape shape, double x, double y) {
        var content = new ContentStreamBuilder(sb);
        switch (shape.Kind) {
            case OfficeIMO.Drawing.OfficeShapeKind.RoundedRectangle:
                if (shape.CornerRadius <= 0) {
                    content.Rectangle(x, y, shape.Width, shape.Height);
                } else {
                    AppendRoundedPath(content, x, y, shape.Width, shape.Height, shape.CornerRadius);
                    content.ClosePath();
                }
                content.ClipPath().EndPath();
                break;
            case OfficeIMO.Drawing.OfficeShapeKind.Rectangle:
                content.Rectangle(x, y, shape.Width, shape.Height).ClipPath().EndPath();
                break;
            case OfficeIMO.Drawing.OfficeShapeKind.Ellipse:
                AppendEllipsePath(content, x, y, shape.Width, shape.Height);
                content.ClipPath().EndPath();
                break;
            case OfficeIMO.Drawing.OfficeShapeKind.Polygon:
                AppendPathCommands(content, ConvertPolygonToPath(shape.Points), x, y, shape.Height);
                content.ClosePath().ClipPath(shape.FillRule).EndPath();
                break;
            case OfficeIMO.Drawing.OfficeShapeKind.Path:
                AppendPathCommands(content, shape.PathCommands, x, y, shape.Height);
                content.ClipPath(shape.FillRule).EndPath();
                break;
        }
    }

    private static void AppendLocalShapeClipPath(StringBuilder sb, OfficeIMO.Drawing.OfficeShape shape) {
        var content = new ContentStreamBuilder(sb);
        switch (shape.Kind) {
            case OfficeIMO.Drawing.OfficeShapeKind.RoundedRectangle:
                if (shape.CornerRadius <= 0) {
                    content.Rectangle(0, 0, shape.Width, shape.Height);
                } else {
                    AppendRoundedPath(content, 0, 0, shape.Width, shape.Height, shape.CornerRadius);
                    content.ClosePath();
                }
                content.ClipPath().EndPath();
                break;
            case OfficeIMO.Drawing.OfficeShapeKind.Rectangle:
                content.Rectangle(0, 0, shape.Width, shape.Height).ClipPath().EndPath();
                break;
            case OfficeIMO.Drawing.OfficeShapeKind.Ellipse:
                AppendEllipsePath(content, 0, 0, shape.Width, shape.Height);
                content.ClipPath().EndPath();
                break;
            case OfficeIMO.Drawing.OfficeShapeKind.Polygon:
                AppendLocalPathCommands(content, ConvertPolygonToPath(shape.Points));
                content.ClosePath().ClipPath(shape.FillRule).EndPath();
                break;
            case OfficeIMO.Drawing.OfficeShapeKind.Path:
                AppendLocalPathCommands(content, shape.PathCommands);
                content.ClipPath(shape.FillRule).EndPath();
                break;
        }
    }

    private static System.Collections.Generic.List<OfficeIMO.Drawing.OfficePathCommand> ConvertPolygonToPath(System.Collections.Generic.IReadOnlyList<OfficeIMO.Drawing.OfficePoint> points) {
        var commands = new System.Collections.Generic.List<OfficeIMO.Drawing.OfficePathCommand>(points.Count);
        if (points.Count == 0) {
            return commands;
        }

        commands.Add(OfficeIMO.Drawing.OfficePathCommand.MoveTo(points[0]));
        for (int i = 1; i < points.Count; i++) {
            commands.Add(OfficeIMO.Drawing.OfficePathCommand.LineTo(points[i]));
        }

        return commands;
    }

    // Each intersection is a further clip operator, so the PDF clip is their exact intersection.
    private static void AppendClipPath(StringBuilder sb, OfficeIMO.Drawing.OfficeClipPath clipPath, double x, double y, double shapeHeight) {
        AppendSingleClipPath(sb, clipPath, x, y, shapeHeight);
        for (int i = 0; i < clipPath.Intersections.Count; i++) AppendSingleClipPath(sb, clipPath.Intersections[i], x, y, shapeHeight);
    }

    private static void AppendSingleClipPath(StringBuilder sb, OfficeIMO.Drawing.OfficeClipPath clipPath, double x, double y, double shapeHeight) {
        var content = new ContentStreamBuilder(sb);
        switch (clipPath.Kind) {
            case OfficeIMO.Drawing.OfficeClipPathKind.Empty:
                content.Rectangle(x, y + shapeHeight, 0D, 0D).ClipPath().EndPath();
                break;
            case OfficeIMO.Drawing.OfficeClipPathKind.Rectangle:
                content.Rectangle(x, y + shapeHeight - clipPath.Height, clipPath.Width, clipPath.Height).ClipPath().EndPath();
                break;
            case OfficeIMO.Drawing.OfficeClipPathKind.RoundedRectangle:
                if (clipPath.CornerRadius <= 0) {
                    content.Rectangle(x, y + shapeHeight - clipPath.Height, clipPath.Width, clipPath.Height);
                } else {
                    AppendRoundedPath(content, x, y + shapeHeight - clipPath.Height, clipPath.Width, clipPath.Height, clipPath.CornerRadius);
                    content.ClosePath();
                }
                content.ClipPath().EndPath();
                break;
            case OfficeIMO.Drawing.OfficeClipPathKind.Path:
                AppendPathCommands(content, clipPath.Commands, x, y, shapeHeight);
                content.ClipPath(clipPath.FillRule).EndPath();
                break;
        }
    }

    private static void AppendLocalClipPath(StringBuilder sb, OfficeIMO.Drawing.OfficeClipPath clipPath) {
        AppendSingleLocalClipPath(sb, clipPath);
        for (int i = 0; i < clipPath.Intersections.Count; i++) AppendSingleLocalClipPath(sb, clipPath.Intersections[i]);
    }

    private static void AppendSingleLocalClipPath(StringBuilder sb, OfficeIMO.Drawing.OfficeClipPath clipPath) {
        var content = new ContentStreamBuilder(sb);
        switch (clipPath.Kind) {
            case OfficeIMO.Drawing.OfficeClipPathKind.Empty:
                content.Rectangle(0D, 0D, 0D, 0D).ClipPath().EndPath();
                break;
            case OfficeIMO.Drawing.OfficeClipPathKind.Rectangle:
                content.Rectangle(0, 0, clipPath.Width, clipPath.Height).ClipPath().EndPath();
                break;
            case OfficeIMO.Drawing.OfficeClipPathKind.RoundedRectangle:
                if (clipPath.CornerRadius <= 0) {
                    content.Rectangle(0, 0, clipPath.Width, clipPath.Height);
                } else {
                    AppendRoundedPath(content, 0, 0, clipPath.Width, clipPath.Height, clipPath.CornerRadius);
                    content.ClosePath();
                }
                content.ClipPath().EndPath();
                break;
            case OfficeIMO.Drawing.OfficeClipPathKind.Path:
                AppendLocalPathCommands(content, clipPath.Commands);
                content.ClipPath(clipPath.FillRule).EndPath();
                break;
        }
    }

    private static void AppendEllipsePath(StringBuilder sb, double x, double y, double w, double h) {
        double rx = w / 2;
        double ry = h / 2;
        double cx = x + rx;
        double cy = y + ry;
        const double kappa = 0.5522847498307936;
        double ox = rx * kappa;
        double oy = ry * kappa;

        sb.Append(F(cx + rx)).Append(' ').Append(F(cy)).Append(" m\n");
        sb.Append(F(cx + rx)).Append(' ').Append(F(cy + oy)).Append(' ').Append(F(cx + ox)).Append(' ').Append(F(cy + ry)).Append(' ').Append(F(cx)).Append(' ').Append(F(cy + ry)).Append(" c\n");
        sb.Append(F(cx - ox)).Append(' ').Append(F(cy + ry)).Append(' ').Append(F(cx - rx)).Append(' ').Append(F(cy + oy)).Append(' ').Append(F(cx - rx)).Append(' ').Append(F(cy)).Append(" c\n");
        sb.Append(F(cx - rx)).Append(' ').Append(F(cy - oy)).Append(' ').Append(F(cx - ox)).Append(' ').Append(F(cy - ry)).Append(' ').Append(F(cx)).Append(' ').Append(F(cy - ry)).Append(" c\n");
        sb.Append(F(cx + ox)).Append(' ').Append(F(cy - ry)).Append(' ').Append(F(cx + rx)).Append(' ').Append(F(cy - oy)).Append(' ').Append(F(cx + rx)).Append(' ').Append(F(cy)).Append(" c\n");
    }

    private static void ApplyLocalTransform(StringBuilder sb, OfficeIMO.Drawing.OfficeTransform transform, double x, double y, double h) {
        new ContentStreamBuilder(sb)
            .TransformMatrix(
                NormalizePdfZero(transform.M11),
                NormalizePdfZero(-transform.M12),
                NormalizePdfZero(transform.M21),
                NormalizePdfZero(-transform.M22),
                x + transform.OffsetX,
                y + h - transform.OffsetY);
    }

    private static double NormalizePdfZero(double value) => Math.Abs(value) < 0.000000000001D ? 0D : value;

    private static void ApplyStrokeStyle(ContentStreamBuilder content, OfficeIMO.Drawing.OfficeStrokeDashStyle dashStyle, double strokeWidth, OfficeIMO.Drawing.OfficeStrokeLineCap? strokeLineCap, OfficeIMO.Drawing.OfficeStrokeLineJoin? strokeLineJoin) {
        if (strokeLineCap.HasValue) {
            content.LineCap(LineCapValue(strokeLineCap.GetValueOrDefault()));
        }

        if (strokeLineJoin.HasValue) {
            content.LineJoin(LineJoinValue(strokeLineJoin.GetValueOrDefault()));
        }

        ApplyStrokeDashStyle(content, dashStyle, strokeWidth, strokeLineCap.HasValue);
    }

    private static void ApplyStrokeStyle(ContentStreamBuilder content, OfficeIMO.Drawing.OfficeShape shape) {
        if (shape.StrokeLineCap.HasValue) {
            content.LineCap(LineCapValue(shape.StrokeLineCap.GetValueOrDefault()));
        }
        if (shape.StrokeLineJoin.HasValue) {
            content.LineJoin(LineJoinValue(shape.StrokeLineJoin.GetValueOrDefault()));
        }
        if (shape.StrokeMiterLimit >= 1D && !double.IsNaN(shape.StrokeMiterLimit) && !double.IsInfinity(shape.StrokeMiterLimit)) {
            content.MiterLimit(shape.StrokeMiterLimit);
        }
        if (shape.StrokeDashArray.Count > 0) {
            content.StrokeDash(shape.StrokeDashArray, shape.StrokeDashOffset);
        } else {
            ApplyStrokeDashStyle(content, shape.StrokeDashStyle, shape.StrokeWidth, shape.StrokeLineCap.HasValue);
        }
    }

    private static void ApplyStrokeDashStyle(ContentStreamBuilder content, OfficeIMO.Drawing.OfficeStrokeDashStyle dashStyle, double strokeWidth, bool hasExplicitLineCap) {
        if (!hasExplicitLineCap && PdfPresetLineCap(dashStyle) == OfficeIMO.Drawing.OfficeStrokeLineCap.Round)
            content.LineCap(1);
        var pattern = PdfPresetDashPattern(dashStyle, strokeWidth);
        if (pattern != null) content.StrokeDash(pattern, 0D);
    }

    private static int LineCapValue(OfficeIMO.Drawing.OfficeStrokeLineCap lineCap) {
        switch (lineCap) {
            case OfficeIMO.Drawing.OfficeStrokeLineCap.Butt:
                return 0;
            case OfficeIMO.Drawing.OfficeStrokeLineCap.Round:
                return 1;
            case OfficeIMO.Drawing.OfficeStrokeLineCap.Square:
                return 2;
            default:
                throw new System.ArgumentOutOfRangeException(nameof(lineCap), "Unsupported stroke line cap.");
        }
    }

    private static int LineJoinValue(OfficeIMO.Drawing.OfficeStrokeLineJoin lineJoin) {
        switch (lineJoin) {
            case OfficeIMO.Drawing.OfficeStrokeLineJoin.Miter:
                return 0;
            case OfficeIMO.Drawing.OfficeStrokeLineJoin.Round:
                return 1;
            case OfficeIMO.Drawing.OfficeStrokeLineJoin.Bevel:
                return 2;
            default:
                throw new System.ArgumentOutOfRangeException(nameof(lineJoin), "Unsupported stroke line join.");
        }
    }

    /// <summary>
    /// Strokes a plain row's outline and its inner column edges in one graphics-state block. Each edge keeps its own
    /// stroke, in the order the separate helpers drew them, so the painted result is unchanged.
    /// </summary>
    private static void DrawPlainRowBorders(StringBuilder sb, TableBlock table, global::OfficeIMO.OfficeColor color, double widthStroke,
        int rowIndex, int columns, IReadOnlyList<double> columnWidths, double columnGap, double x, double y, double width, double height, bool artifact, PaintGrid? grid = null) {
        if (grid != null) {
            DrawRowRect(sb, color, widthStroke, x, y, width, height, artifact, grid);
            double inner = x;
            for (int column = 0; column < columns - 1; column++) {
                inner += columnWidths[column];
                if (!IsTableBoundaryInsideSpannedCell(table, rowIndex, column, columns))
                    DrawVLine(sb, color, widthStroke, inner, y + height, y, artifact, grid);
                inner += columnGap;
            }
            return;
        }
        AppendArtifactBegin(sb, artifact);
        var content = new ContentStreamBuilder(sb)
            .SaveState()
            .StrokeColor(color)
            .LineWidth(widthStroke)
            .Rectangle(x, y, width, height)
            .StrokePath();
        double edge = x;
        for (int column = 0; column < columns - 1; column++) {
            edge += columnWidths[column];
            if (!IsTableBoundaryInsideSpannedCell(table, rowIndex, column, columns))
                content.MoveTo(edge, y + height).LineTo(edge, y).StrokePath();
            edge += columnGap;
        }
        content.RestoreState();
        AppendArtifactEnd(sb, artifact);
    }

    private static void DrawVLine(StringBuilder sb, global::OfficeIMO.OfficeColor color, double widthStroke, double x, double yTop, double yBottom, bool artifact = false, PaintGrid? grid = null) {
        if (grid is { } device) {
            device.FillLine(sb, color, widthStroke, x, yTop, x, yBottom, artifact);
            return;
        }
        AppendArtifactBegin(sb, artifact);
        new ContentStreamBuilder(sb)
            .SaveState()
            .StrokeColor(color)
            .LineWidth(widthStroke)
            .MoveTo(x, yTop)
            .LineTo(x, yBottom)
            .StrokePath()
            .RestoreState();
        AppendArtifactEnd(sb, artifact);
    }

    private static void DrawHLine(StringBuilder sb, global::OfficeIMO.OfficeColor color, double widthStroke, double x1, double x2, double y, bool artifact = false, PaintGrid? grid = null) {
        if (grid is { } device) {
            device.FillLine(sb, color, widthStroke, x1, y, x2, y, artifact);
            return;
        }
        AppendArtifactBegin(sb, artifact);
        new ContentStreamBuilder(sb)
            .SaveState()
            .StrokeColor(color)
            .LineWidth(widthStroke)
            .MoveTo(x1, y)
            .LineTo(x2, y)
            .StrokePath()
            .RestoreState();
        AppendArtifactEnd(sb, artifact);
    }

    private static void DrawCellBorder(StringBuilder sb, PdfCellBorder border, double x, double y, double w, double h, bool artifact = false, double[]? rowSegmentHeights = null, double[]? columnSegmentWidths = null, TableCellContentFrame? diagonalFrame = null, CollapsedTableBorders? collapsedBorders = null, PaintGrid? grid = null) {
        if (border.PaintInsideFrame) {
            InsetCellBorderToFrame(border, ref x, ref y, ref w, ref h);
        }
        if (collapsedBorders?.Breaks == null && !border.Color.HasValue &&
            border.TopBorderSnapshot == null &&
            border.RightBorderSnapshot == null &&
            border.BottomBorderSnapshot == null &&
            border.LeftBorderSnapshot == null &&
            border.DiagonalUpBorderSnapshot == null &&
            border.DiagonalDownBorderSnapshot == null) {
            return;
        }

        if (collapsedBorders == null && border.Color.HasValue &&
            border.Width.ToPoints() > 0 &&
            border.DashStyle == OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid &&
            border.LineStyle == PdfCellBorderLineStyle.Standard &&
            border.TopBorderSnapshot == null &&
            border.RightBorderSnapshot == null &&
            border.BottomBorderSnapshot == null &&
            border.LeftBorderSnapshot == null &&
            border.DiagonalUpBorderSnapshot == null &&
            border.DiagonalDownBorderSnapshot == null &&
            border.Top &&
            border.Right &&
            border.Bottom &&
            border.Left &&
            !border.DiagonalUp &&
            !border.DiagonalDown &&
            !border.HasHiddenSegments) {
            DrawRowRect(sb, border.Color.Value, border.Width.ToPoints(), x, y, w, h, artifact, grid: grid);
            return;
        }

        double x2 = x + w;
        double y2 = y + h;
        PdfCellBorderSide? top = border.Top ? ResolveCellBorderSide(border.TopBorderSnapshot, border) : null;
        PdfCellBorderSide? right = border.Right ? ResolveCellBorderSide(border.RightBorderSnapshot, border) : null;
        PdfCellBorderSide? bottom = border.Bottom ? ResolveCellBorderSide(border.BottomBorderSnapshot, border) : null;
        PdfCellBorderSide? left = border.Left ? ResolveCellBorderSide(border.LeftBorderSnapshot, border) : null;
        if (collapsedBorders != null) {
            collapsedBorders.Add(true, border.TopPriority, border.Top, top, x, x2, y2,
                (output, start, end) => DrawCellHBorder(output, top, start, end, y2, -1D, artifact,
                    start == x ? left : null, end == x2 ? right : null, grid: grid, frameEdge: collapsedBorders.PaintsFrameEdge), border.HiddenTopColumnSegments, columnSegmentWidths);
            collapsedBorders.Add(false, border.BottomPriority, border.Bottom, bottom, x, x2, y,
                (output, start, end) => DrawCellHBorder(output, bottom, start, end, y, 1D, artifact,
                    start == x ? left : null, end == x2 ? right : null, grid: grid, frameEdge: collapsedBorders.PaintsFrameEdge), border.HiddenBottomColumnSegments, columnSegmentWidths);
            if (collapsedBorders.Breaks != null && border.BottomPriority == PdfCellBorderPriority.Cell) collapsedBorders.AddClosing(y, null);
            else if (collapsedBorders.Breaks != null) {
                PdfCellBorderSide? lastLeft = border.HiddenLeftRowSegments?.Contains((rowSegmentHeights?.Length ?? 1) - 1) == true ? null : left;
                PdfCellBorderSide? lastRight = border.HiddenRightRowSegments?.Contains((rowSegmentHeights?.Length ?? 1) - 1) == true ? null : right;
                collapsedBorders.AddClosing(y, (output, side, closingY) => {
                    // A thick line lies below the row, so the lines at its sides go on to meet it.
                    if (closingY < y) {
                        DrawCellVBorder(output, lastLeft, x, y, closingY, 1D, artifact, null, side, grid);
                        DrawCellVBorder(output, lastRight, x2, y, closingY, -1D, artifact, null, side, grid);
                    }
                    DrawCellHBorder(output, side, x, x2, closingY, 1D, artifact, lastLeft, lastRight, grid, frameEdge: true);
                });
            }
        } else if (border.Top) DrawCellHBorderSegments(sb, top, x, x2, y2, -1D, border.HiddenTopColumnSegments, columnSegmentWidths, artifact, left, right, grid: grid);
        if (border.Right) DrawCellVBorderSegments(sb, right, x2, y2, y, -1D, border.HiddenRightRowSegments, rowSegmentHeights, artifact, top, bottom, grid: grid);
        if (collapsedBorders == null && border.Bottom) DrawCellHBorderSegments(sb, bottom, x, x2, y, 1D, border.HiddenBottomColumnSegments, columnSegmentWidths, artifact, left, right, grid: grid);
        if (border.Left) DrawCellVBorderSegments(sb, left, x, y2, y, 1D, border.HiddenLeftRowSegments, rowSegmentHeights, artifact, top, bottom, grid: grid);
        DrawTableCellDiagonals(sb, border, x, y, w, h, diagonalFrame, artifact);
    }

    private static bool HasRenderableCellBorder(PdfCellBorder? border) =>
        border != null &&
        ((border.Color.HasValue && border.Width.ToPoints() > 0) ||
         IsRenderableCellBorderSide(border.TopBorderSnapshot) ||
         IsRenderableCellBorderSide(border.RightBorderSnapshot) ||
         IsRenderableCellBorderSide(border.BottomBorderSnapshot) ||
         IsRenderableCellBorderSide(border.LeftBorderSnapshot) ||
         (border.DiagonalUp && IsRenderableCellBorderSide(ResolveCellBorderSide(border.DiagonalUpBorderSnapshot, border))) ||
         (border.DiagonalDown && IsRenderableCellBorderSide(ResolveCellBorderSide(border.DiagonalDownBorderSnapshot, border))));

    private static bool IsRenderableCellBorderSide(PdfCellBorderSide? border) =>
        border?.Color != null && border.Width.ToPoints() > 0;

    private static double[]? GetCellBorderSegmentLengths(double[] lengths, int start, int span, double gap) {
        if (span <= 1 || start < 0 || start > lengths.Length - span) {
            return null;
        }

        var segments = new double[span];
        for (int index = 0; index < span; index++) {
            segments[index] = lengths[start + index] + (index < span - 1 ? gap : 0D);
        }
        return segments;
    }

    private static void DrawCellHBorderSegments(StringBuilder sb, PdfCellBorderSide? side, double x1, double x2, double y, double doubleLineDirection, System.Collections.Generic.ISet<int>? hidden, double[]? widths, bool artifact, PdfCellBorderSide? leftSide, PdfCellBorderSide? rightSide, PaintGrid? grid = null) {
        if (hidden == null || hidden.Count == 0 || widths == null) {
            DrawCellHBorder(sb, side, x1, x2, y, doubleLineDirection, artifact, leftSide, rightSide, grid: grid);
            return;
        }

        double left = x1;
        for (int index = 0; index < widths.Length; index++) {
            if (left >= x2) break;
            double right = Math.Min(x2, index == widths.Length - 1 ? x2 : left + widths[index]);
            if (!hidden.Contains(index) && right > left) {
                DrawCellHBorder(sb, side, left, right, y, doubleLineDirection, artifact,
                    left == x1 ? leftSide : null, right == x2 ? rightSide : null, grid: grid);
            }
            left = right;
        }
    }

    private static void DrawCellVBorderSegments(StringBuilder sb, PdfCellBorderSide? side, double x, double yTop, double yBottom, double doubleLineDirection, System.Collections.Generic.ISet<int>? hidden, double[]? heights, bool artifact, PdfCellBorderSide? topSide, PdfCellBorderSide? bottomSide, PaintGrid? grid = null) {
        if (hidden == null || hidden.Count == 0 || heights == null) {
            DrawCellVBorder(sb, side, x, yTop, yBottom, doubleLineDirection, artifact, topSide, bottomSide, grid: grid);
            return;
        }

        double top = yTop;
        for (int index = 0; index < heights.Length; index++) {
            if (top <= yBottom) break;
            double bottom = Math.Max(yBottom, index == heights.Length - 1 ? yBottom : top - heights[index]);
            if (!hidden.Contains(index) && top > bottom) {
                DrawCellVBorder(sb, side, x, top, bottom, doubleLineDirection, artifact,
                    top == yTop ? topSide : null, bottom == yBottom ? bottomSide : null, grid: grid);
            }
            top = bottom;
        }
    }

    private static PdfCellBorderSide? ResolveCellBorderSide(PdfCellBorderSide? sideBorder, PdfCellBorder border) =>
        sideBorder ?? border.UniformSide;

    private static void DrawCellHBorder(StringBuilder sb, PdfCellBorderSide? border, double x1, double x2, double y, double doubleLineDirection, bool artifact = false, PdfCellBorderSide? leftSide = null, PdfCellBorderSide? rightSide = null, PaintGrid? grid = null, bool frameEdge = false) {
        if (border?.Color == null || border.Width.ToPoints() <= 0) {
            return;
        }

        y += border.PaintRise;
        if (PaintsStrokes(border, leftSide, rightSide, grid)) {
            DrawCellStrokes(sb, border, horizontal: true, y, doubleLineDirection, x1, x2, leftSide, rightSide, artifact, grid, border.Interior && !frameEdge);
            return;
        }
        // The corner belongs to the horizontal line, which reaches to the outer side of the lines it meets.
        if (PaintsCorners(border, grid)) {
            x1 -= IsRenderableCellBorderSide(leftSide) ? leftSide!.Width.ToPoints() / 2D : 0D;
            x2 += IsRenderableCellBorderSide(rightSide) ? rightSide!.Width.ToPoints() / 2D : 0D;
        }
        DrawStyledHLine(sb, border.Color.Value, border.Width.ToPoints(), border.DashStyle,
            x1 - GetCellBorderPairOutset(leftSide), x2 + GetCellBorderPairOutset(rightSide),
            y - doubleLineDirection * GetCellBorderPairOutset(border), artifact, border.DashPattern, grid: grid);
        if (border.LineStyle == PdfCellBorderLineStyle.TwoLine) {
            DrawStyledHLine(sb, border.Color.Value, border.Width.ToPoints(), border.DashStyle,
                x1 + GetCellBorderPairInset(leftSide), x2 - GetCellBorderPairInset(rightSide),
                y + doubleLineDirection * GetCellBorderPairInset(border), artifact, border.DashPattern, grid: grid);
        }
    }

    private static void DrawCellVBorder(StringBuilder sb, PdfCellBorderSide? border, double x, double yTop, double yBottom, double doubleLineDirection, bool artifact = false, PdfCellBorderSide? topSide = null, PdfCellBorderSide? bottomSide = null, PaintGrid? grid = null) {
        if (border?.Color == null || border.Width.ToPoints() <= 0) {
            return;
        }

        // A top rule that is painted higher is still met; the line above a bottom rule already reaches past it.
        yTop += topSide?.PaintRise ?? 0D;
        if (PaintsStrokes(border, topSide, bottomSide, grid)) {
            DrawCellStrokes(sb, border, horizontal: false, x, doubleLineDirection, yBottom, yTop, bottomSide, topSide, artifact, grid, border.Interior);
            return;
        }
        DrawStyledVLine(sb, border.Color.Value, border.Width.ToPoints(), border.DashStyle,
            x - doubleLineDirection * GetCellBorderPairOutset(border),
            yTop + GetCellBorderPairOutset(topSide), yBottom - GetCellBorderPairOutset(bottomSide), artifact, border.DashPattern, grid: grid);
        if (border.LineStyle == PdfCellBorderLineStyle.TwoLine) {
            DrawStyledVLine(sb, border.Color.Value, border.Width.ToPoints(), border.DashStyle,
                x + doubleLineDirection * GetCellBorderPairInset(border),
                yTop - GetCellBorderPairInset(topSide), yBottom + GetCellBorderPairInset(bottomSide), artifact, border.DashPattern, grid: grid);
        }
    }

    private static void DrawCellDiagonalBorder(StringBuilder sb, PdfCellBorderSide? border, double x1, double y1, double x2, double y2, bool diagonalUp, bool artifact = false) {
        if (border?.Color == null || border.Width.ToPoints() <= 0) {
            return;
        }

        double startX = x1;
        double startY = diagonalUp ? y1 : y2;
        double endX = x2;
        double endY = diagonalUp ? y2 : y1;
        DrawStyledLine(sb, border.Color.Value, border.Width.ToPoints(), border.DashStyle, startX, startY, endX, endY, artifact);

        if (border.LineStyle == PdfCellBorderLineStyle.TwoLine) {
            double length = Math.Sqrt(Math.Pow(endX - startX, 2D) + Math.Pow(endY - startY, 2D));
            if (length > 0D) {
                double gap = border.PairGap;
                double offsetX = -(endY - startY) / length * gap;
                double offsetY = (endX - startX) / length * gap;
                DrawStyledLine(sb, border.Color.Value, border.Width.ToPoints(), border.DashStyle, startX + offsetX, startY + offsetY, endX + offsetX, endY + offsetY, artifact);
            }
        }
    }

    private static void DrawStyledHLine(StringBuilder sb, global::OfficeIMO.OfficeColor color, double widthStroke, OfficeIMO.Drawing.OfficeStrokeDashStyle dashStyle, double x1, double x2, double y, bool artifact = false, double[]? dashPattern = null, PaintGrid? grid = null) {
        if (grid is { } device && dashPattern == null && dashStyle == OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid) {
            device.FillLine(sb, color, widthStroke, x1, y, x2, y, artifact);
            return;
        }
        if (grid?.Lines is { } lines && !lines.TryAddDashed(ref sb, color, widthStroke, dashStyle, dashPattern, x1, y, x2, y)) return;
        AppendArtifactBegin(sb, artifact);
        ContentStreamBuilder content = new ContentStreamBuilder(sb)
            .SaveState()
            .StrokeColor(color)
            .LineWidth(widthStroke);
        if (dashPattern == null) ApplyStrokeDashStyle(content, dashStyle, widthStroke, hasExplicitLineCap: false);
        else content.StrokeDash(dashPattern.Select(length => length * widthStroke).ToArray(), 0D);
        content
            .MoveTo(x1, y)
            .LineTo(x2, y)
            .StrokePath()
            .RestoreState();
        AppendArtifactEnd(sb, artifact);
    }

    private static void DrawStyledLine(StringBuilder sb, global::OfficeIMO.OfficeColor color, double widthStroke, OfficeIMO.Drawing.OfficeStrokeDashStyle dashStyle, double x1, double y1, double x2, double y2, bool artifact = false) {
        AppendArtifactBegin(sb, artifact);
        ContentStreamBuilder content = new ContentStreamBuilder(sb)
            .SaveState()
            .StrokeColor(color)
            .LineWidth(widthStroke);
        ApplyStrokeDashStyle(content, dashStyle, widthStroke, hasExplicitLineCap: false);
        content
            .MoveTo(x1, y1)
            .LineTo(x2, y2)
            .StrokePath()
            .RestoreState();
        AppendArtifactEnd(sb, artifact);
    }

    private static void DrawStyledVLine(StringBuilder sb, global::OfficeIMO.OfficeColor color, double widthStroke, OfficeIMO.Drawing.OfficeStrokeDashStyle dashStyle, double x, double yTop, double yBottom, bool artifact = false, double[]? dashPattern = null, PaintGrid? grid = null) {
        if (grid is { } device && dashPattern == null && dashStyle == OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid) {
            device.FillLine(sb, color, widthStroke, x, yTop, x, yBottom, artifact);
            return;
        }
        if (grid?.Lines is { } lines && !lines.TryAddDashed(ref sb, color, widthStroke, dashStyle, dashPattern, x, yTop, x, yBottom)) return;
        AppendArtifactBegin(sb, artifact);
        ContentStreamBuilder content = new ContentStreamBuilder(sb)
            .SaveState()
            .StrokeColor(color)
            .LineWidth(widthStroke);
        if (dashPattern == null) ApplyStrokeDashStyle(content, dashStyle, widthStroke, hasExplicitLineCap: false);
        else content.StrokeDash(dashPattern.Select(length => length * widthStroke).ToArray(), 0D);
        content
            .MoveTo(x, yTop)
            .LineTo(x, yBottom)
            .StrokePath()
            .RestoreState();
        AppendArtifactEnd(sb, artifact);
    }

    private static void AppendArtifactBegin(StringBuilder sb, bool enabled) {
        if (enabled) {
            sb.Append(PdfPageContentCompactor.LayoutArtifactBegin);
        }
    }

    private static void AppendArtifactEnd(StringBuilder sb, bool enabled) {
        if (enabled) {
            sb.Append("EMC\n");
        }
    }

    private static void WriteCell(StringBuilder sb, string fontRes, double fontSize, double x, double y, string text, global::OfficeIMO.OfficeColor? color, PdfCreateOptions opts) {
        var effective = color ?? opts.DefaultTextColor;
        PdfStandardFont font = ResolveFontFromResourceName(fontRes, ChooseNormal(opts.DefaultFont));
        new ContentStreamBuilder(sb)
            .BeginText()
            .Font(fontRes, fontSize, opts.NeedsSyntheticOblique(font), syntheticBold: opts.NeedsSyntheticBold(font))
            .FillColor(effective ?? global::OfficeIMO.OfficeColor.Black)
            .TextMatrix(x, y)
            .ShowText(EncodeTextShowCommand(text, font, opts), fontSize)
            .EndText();
    }

    private static void WriteClippedCell(StringBuilder sb, string fontRes, double fontSize, double x, double y, string text, global::OfficeIMO.OfficeColor? color, PdfCreateOptions opts, double clipX, double clipY, double clipWidth, double clipHeight) {
        new ContentStreamBuilder(sb)
            .SaveState()
            .Rectangle(clipX, clipY, clipWidth, clipHeight)
            .ClipPath()
            .EndPath();

        WriteCell(sb, fontRes, fontSize, x, y, text, color, opts);

        new ContentStreamBuilder(sb)
            .RestoreState();
    }
}
