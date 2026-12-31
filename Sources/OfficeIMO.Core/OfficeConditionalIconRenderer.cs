using System.Text;

namespace OfficeIMO.Drawing;

/// <summary>
/// Shared dependency-free renderer for compact conditional-formatting icon shapes.
/// </summary>
internal static partial class OfficeConditionalIconRenderer {

    /// <summary>
    /// Draws a conditional-formatting icon on a raster canvas.
    /// </summary>
    public static void DrawRaster(OfficeRasterCanvas canvas, double x, double y, double size, OfficeConditionalIconKind kind, double scale = 1D) {
        ArgumentNullException.ThrowIfNull(canvas);

        if (size <= 0D || kind == OfficeConditionalIconKind.None) {
            return;
        }

        OfficeColor fill = GetFillColor(kind);
        OfficeColor stroke = GetStrokeColor(kind);
        double strokeWidth = Math.Max(1D, scale);
        switch (kind) {
            case OfficeConditionalIconKind.GreenCheck:
                canvas.DrawLine(x + size * 0.22D, y + size * 0.54D, x + size * 0.42D, y + size * 0.74D, fill, Math.Max(2D, size * 0.14D));
                canvas.DrawLine(x + size * 0.42D, y + size * 0.74D, x + size * 0.80D, y + size * 0.28D, fill, Math.Max(2D, size * 0.14D));
                break;
            case OfficeConditionalIconKind.YellowExclamation:
                DrawRasterCircle(canvas, x, y, size, fill, stroke, strokeWidth);
                canvas.DrawLine(x + size * 0.5D, y + size * 0.25D, x + size * 0.5D, y + size * 0.60D, OfficeColor.White, Math.Max(2D, size * 0.12D));
                canvas.FillEllipse(x + size * 0.44D, y + size * 0.72D, size * 0.12D, size * 0.12D, OfficeColor.White);
                break;
            case OfficeConditionalIconKind.RedCross:
                canvas.DrawLine(x + size * 0.25D, y + size * 0.25D, x + size * 0.75D, y + size * 0.75D, fill, Math.Max(2D, size * 0.14D));
                canvas.DrawLine(x + size * 0.75D, y + size * 0.25D, x + size * 0.25D, y + size * 0.75D, fill, Math.Max(2D, size * 0.14D));
                break;
            case OfficeConditionalIconKind.GreenCircle:
            case OfficeConditionalIconKind.LightGreenCircle:
            case OfficeConditionalIconKind.YellowCircle:
            case OfficeConditionalIconKind.OrangeCircle:
            case OfficeConditionalIconKind.RedCircle:
                DrawRasterCircle(canvas, x, y, size, fill, stroke, strokeWidth);
                break;
            case OfficeConditionalIconKind.RatingOne:
            case OfficeConditionalIconKind.RatingTwo:
            case OfficeConditionalIconKind.RatingThree:
            case OfficeConditionalIconKind.RatingFour:
            case OfficeConditionalIconKind.RatingFive:
                DrawRasterRatingStar(canvas, x, y, size, fill, stroke, strokeWidth);
                break;
            case OfficeConditionalIconKind.QuarterEmpty:
            case OfficeConditionalIconKind.QuarterOne:
            case OfficeConditionalIconKind.QuarterTwo:
            case OfficeConditionalIconKind.QuarterThree:
            case OfficeConditionalIconKind.QuarterFull:
                DrawRasterQuarterPie(canvas, x, y, size, GetQuarterFillCount(kind), fill, stroke, strokeWidth);
                break;
            case OfficeConditionalIconKind.GreenFlag:
            case OfficeConditionalIconKind.YellowFlag:
            case OfficeConditionalIconKind.RedFlag:
                DrawRasterFlag(canvas, x, y, size, fill, stroke, strokeWidth);
                break;
            default:
                IReadOnlyList<OfficePoint> points = CreateArrowPoints(x, y, size, kind);
                canvas.FillPolygon(points, fill);
                canvas.DrawPolygon(points, stroke, strokeWidth);
                break;
        }
    }

    /// <summary>
    /// Appends SVG markup for a conditional-formatting icon.
    /// </summary>
    public static StringBuilder AppendSvg(StringBuilder builder, double x, double y, double size, OfficeConditionalIconKind kind, double scale = 1D) {
        ArgumentNullException.ThrowIfNull(builder);

        if (size <= 0D || kind == OfficeConditionalIconKind.None) {
            return builder;
        }

        OfficeColor fill = GetFillColor(kind);
        OfficeColor stroke = GetStrokeColor(kind);
        double strokeWidth = Math.Max(1D, scale);
        switch (kind) {
            case OfficeConditionalIconKind.GreenCheck:
                AppendSvgLine(builder, x + size * 0.22D, y + size * 0.54D, x + size * 0.42D, y + size * 0.74D, fill, size * 0.14D);
                AppendSvgLine(builder, x + size * 0.42D, y + size * 0.74D, x + size * 0.80D, y + size * 0.28D, fill, size * 0.14D);
                break;
            case OfficeConditionalIconKind.YellowExclamation:
                AppendSvgCircle(builder, x, y, size, fill, stroke, Math.Max(1D, size / 14D));
                AppendSvgLine(builder, x + size * 0.5D, y + size * 0.25D, x + size * 0.5D, y + size * 0.60D, OfficeColor.White, size * 0.12D);
                builder.AppendCircleElement(x + size * 0.5D, y + size * 0.78D, size * 0.06D, OfficeColor.White);
                break;
            case OfficeConditionalIconKind.RedCross:
                AppendSvgLine(builder, x + size * 0.25D, y + size * 0.25D, x + size * 0.75D, y + size * 0.75D, fill, size * 0.14D);
                AppendSvgLine(builder, x + size * 0.75D, y + size * 0.25D, x + size * 0.25D, y + size * 0.75D, fill, size * 0.14D);
                break;
            case OfficeConditionalIconKind.GreenCircle:
            case OfficeConditionalIconKind.LightGreenCircle:
            case OfficeConditionalIconKind.YellowCircle:
            case OfficeConditionalIconKind.OrangeCircle:
            case OfficeConditionalIconKind.RedCircle:
                AppendSvgCircle(builder, x, y, size, fill, stroke, Math.Max(1D, size / 14D));
                break;
            case OfficeConditionalIconKind.RatingOne:
            case OfficeConditionalIconKind.RatingTwo:
            case OfficeConditionalIconKind.RatingThree:
            case OfficeConditionalIconKind.RatingFour:
            case OfficeConditionalIconKind.RatingFive:
                AppendSvgRatingStar(builder, x, y, size, fill, stroke, strokeWidth);
                break;
            case OfficeConditionalIconKind.QuarterEmpty:
            case OfficeConditionalIconKind.QuarterOne:
            case OfficeConditionalIconKind.QuarterTwo:
            case OfficeConditionalIconKind.QuarterThree:
            case OfficeConditionalIconKind.QuarterFull:
                AppendSvgQuarterPie(builder, x, y, size, GetQuarterFillCount(kind), fill, stroke, strokeWidth);
                break;
            case OfficeConditionalIconKind.GreenFlag:
            case OfficeConditionalIconKind.YellowFlag:
            case OfficeConditionalIconKind.RedFlag:
                AppendSvgFlag(builder, x, y, size, fill, stroke, strokeWidth);
                break;
            default:
                IReadOnlyList<OfficePoint> points = CreateArrowPoints(x, y, size, kind);
                var attributes = new StringBuilder()
                    .AppendPaintAttribute("fill", fill)
                    .AppendPaintAttribute("stroke", stroke)
                    .AppendNumberAttribute("stroke-width", strokeWidth)
                    .ToString();
                builder.AppendPathElement(OfficeSvgFormatting.FormatMoveLinePathData(points, closePath: true), attributes);
                break;
        }

        return builder;
    }

    private static void DrawRasterCircle(OfficeRasterCanvas canvas, double x, double y, double size, OfficeColor fill, OfficeColor stroke, double strokeWidth) {
        canvas.FillEllipse(x, y, size, size, fill);
        canvas.DrawEllipse(x, y, size, size, stroke, strokeWidth);
    }

    private static void DrawRasterFlag(OfficeRasterCanvas canvas, double x, double y, double size, OfficeColor fill, OfficeColor stroke, double strokeWidth) {
        double poleX = x + size * 0.24D;
        double poleTop = y + size * 0.12D;
        double poleBottom = y + size * 0.90D;
        double poleWidth = Math.Max(1D, size * 0.105D);
        IReadOnlyList<OfficePoint> points = CreateFlagPoints(x, y, size);
        canvas.DrawLine(poleX, poleTop, poleX, poleBottom, stroke, poleWidth);
        canvas.FillPolygon(points, fill);
        canvas.DrawPolygon(points, stroke, strokeWidth);
    }

    private static void DrawRasterRatingStar(OfficeRasterCanvas canvas, double x, double y, double size, OfficeColor fill, OfficeColor stroke, double strokeWidth) {
        IReadOnlyList<OfficePoint> points = CreateRatingStarPoints(x, y, size);
        canvas.FillPolygon(points, fill);
        canvas.DrawPolygon(points, stroke, Math.Max(1D, strokeWidth));
    }

    private static void DrawRasterQuarterPie(OfficeRasterCanvas canvas, double x, double y, double size, int quarters, OfficeColor fill, OfficeColor stroke, double strokeWidth) {
        canvas.FillEllipse(x, y, size, size, OfficeColor.White);
        if (quarters >= 4) {
            canvas.FillEllipse(x, y, size, size, fill);
        } else if (quarters > 0) {
            canvas.FillPolygon(CreateQuarterPieRasterPoints(x, y, size, quarters), fill);
        }

        canvas.DrawEllipse(x, y, size, size, stroke, strokeWidth);
    }

    private static void AppendSvgCircle(StringBuilder builder, double x, double y, double size, OfficeColor fill, OfficeColor stroke, double strokeWidth) {
        var attributes = new StringBuilder()
            .AppendPaintAttribute("fill", fill)
            .AppendPaintAttribute("stroke", stroke)
            .AppendNumberAttribute("stroke-width", strokeWidth)
            .ToString();
        builder.AppendCircleElement(x + size / 2D, y + size / 2D, size / 2D, attributes);
    }

    private static void AppendSvgFlag(StringBuilder builder, double x, double y, double size, OfficeColor fill, OfficeColor stroke, double strokeWidth) {
        double poleX = x + size * 0.24D;
        double poleTop = y + size * 0.12D;
        double poleBottom = y + size * 0.90D;
        double poleWidth = Math.Max(1D, size * 0.105D);
        builder.AppendLineElement(poleX, poleTop, poleX, poleBottom, stroke, poleWidth, OfficeStrokeDashStyle.Solid, OfficeStrokeLineCap.Round);
        var flagAttributes = new StringBuilder()
            .AppendPaintAttribute("fill", fill)
            .AppendPaintAttribute("stroke", stroke)
            .AppendNumberAttribute("stroke-width", strokeWidth)
            .AppendAttribute("stroke-linejoin", "round")
            .ToString();
        builder.AppendPolygonElement(CreateFlagPoints(x, y, size), flagAttributes);
    }

    private static void AppendSvgRatingStar(StringBuilder builder, double x, double y, double size, OfficeColor fill, OfficeColor stroke, double strokeWidth) {
        IReadOnlyList<OfficePoint> points = CreateRatingStarPoints(x, y, size);
        var attributes = new StringBuilder()
            .AppendPaintAttribute("fill", fill)
            .AppendPaintAttribute("stroke", stroke)
            .AppendNumberAttribute("stroke-width", Math.Max(1D, strokeWidth))
            .AppendAttribute("stroke-linejoin", "round")
            .ToString();
        builder.AppendPolygonElement(points, attributes);
    }

    private static void AppendSvgQuarterPie(StringBuilder builder, double x, double y, double size, int quarters, OfficeColor fill, OfficeColor stroke, double strokeWidth) {
        builder.AppendCircleElement(
            x + size / 2D,
            y + size / 2D,
            size / 2D,
            new StringBuilder()
                .AppendPaintAttribute("fill", OfficeColor.White)
                .AppendPaintAttribute("stroke", stroke)
                .AppendNumberAttribute("stroke-width", strokeWidth)
                .ToString());

        if (quarters >= 4) {
            builder.AppendCircleElement(x + size / 2D, y + size / 2D, size / 2D - (strokeWidth * 0.5D), fill);
        } else if (quarters > 0) {
            var attributes = new StringBuilder()
                .AppendPaintAttribute("fill", fill)
                .ToString();
            double inset = strokeWidth * 0.5D;
            builder.AppendPathElement(CreateQuarterPieCommands(x + inset, y + inset, size - strokeWidth, quarters), attributes: attributes);
        }

    }

    private static void AppendSvgLine(StringBuilder builder, double x1, double y1, double x2, double y2, OfficeColor color, double width) {
        builder.AppendLineElement(x1, y1, x2, y2, color, Math.Max(1D, width), OfficeStrokeDashStyle.Solid, OfficeStrokeLineCap.Round);
    }

    // The filled quarters are a pie slice whose arc is drawn with cubic Béziers.
    private static IReadOnlyList<OfficePathCommand> CreateQuarterPieCommands(double x, double y, double size, int quarters) {
        double inset = Math.Max(0D, size * 0.04D);
        double radius = Math.Max(1D, (size / 2D) - inset);
        double sweep = Math.PI * 0.5D * Math.Max(0, Math.Min(4, quarters));
        return OfficeGeometry.CreateCircularSectorPathCommands(x + size / 2D, y + size / 2D, radius, 0D, -Math.PI / 2D, sweep);
    }

    // Raster output flattens the curve to within a fraction of a pixel.
    private static IReadOnlyList<OfficePoint> CreateQuarterPieRasterPoints(double x, double y, double size, int quarters) =>
        OfficePathFlattener.Flatten(CreateQuarterPieCommands(x, y, size, quarters), 0D, 0D, 1D)[0].Points;

    private static IReadOnlyList<OfficePoint> CreateFlagPoints(double x, double y, double size) =>
        new[] {
            new OfficePoint(x + size * 0.25D, y + size * 0.14D),
            new OfficePoint(x + size * 0.78D, y + size * 0.18D),
            new OfficePoint(x + size * 0.68D, y + size * 0.38D),
            new OfficePoint(x + size * 0.82D, y + size * 0.58D),
            new OfficePoint(x + size * 0.25D, y + size * 0.52D)
        };

    private static IReadOnlyList<OfficePoint> CreateRatingStarPoints(double x, double y, double size) {
        const int pointCount = 10;
        double centerX = x + size * 0.5D;
        double centerY = y + size * 0.52D;
        double outerRadius = size * 0.44D;
        double innerRadius = size * 0.205D;
        double startAngle = -Math.PI / 2D;
        var points = new OfficePoint[pointCount];
        for (int i = 0; i < pointCount; i++) {
            double radius = i % 2 == 0 ? outerRadius : innerRadius;
            double angle = startAngle + (Math.PI * 2D * i / pointCount);
            points[i] = new OfficePoint(centerX + Math.Cos(angle) * radius, centerY + Math.Sin(angle) * radius);
        }

        return points;
    }

    private static int GetQuarterFillCount(OfficeConditionalIconKind kind) =>
        kind switch {
            OfficeConditionalIconKind.QuarterOne => 1,
            OfficeConditionalIconKind.QuarterTwo => 2,
            OfficeConditionalIconKind.QuarterThree => 3,
            OfficeConditionalIconKind.QuarterFull => 4,
            _ => 0
        };

    private static IReadOnlyList<OfficePoint> CreateArrowPoints(double x, double y, double size, OfficeConditionalIconKind kind) {
        double s = size;
        if (kind == OfficeConditionalIconKind.RedDownArrow || kind == OfficeConditionalIconKind.YellowDownArrow) {
            return new[] {
                new OfficePoint(x + s * 0.36D, y + s * 0.08D),
                new OfficePoint(x + s * 0.64D, y + s * 0.08D),
                new OfficePoint(x + s * 0.64D, y + s * 0.54D),
                new OfficePoint(x + s * 0.86D, y + s * 0.54D),
                new OfficePoint(x + s * 0.50D, y + s * 0.92D),
                new OfficePoint(x + s * 0.14D, y + s * 0.54D),
                new OfficePoint(x + s * 0.36D, y + s * 0.54D)
            };
        }

        if (kind == OfficeConditionalIconKind.YellowSideArrow) {
            return new[] {
                new OfficePoint(x + s * 0.10D, y + s * 0.36D),
                new OfficePoint(x + s * 0.56D, y + s * 0.36D),
                new OfficePoint(x + s * 0.56D, y + s * 0.14D),
                new OfficePoint(x + s * 0.92D, y + s * 0.50D),
                new OfficePoint(x + s * 0.56D, y + s * 0.86D),
                new OfficePoint(x + s * 0.56D, y + s * 0.64D),
                new OfficePoint(x + s * 0.10D, y + s * 0.64D)
            };
        }

        return new[] {
            new OfficePoint(x + s * 0.36D, y + s * 0.92D),
            new OfficePoint(x + s * 0.64D, y + s * 0.92D),
            new OfficePoint(x + s * 0.64D, y + s * 0.46D),
            new OfficePoint(x + s * 0.86D, y + s * 0.46D),
            new OfficePoint(x + s * 0.50D, y + s * 0.08D),
            new OfficePoint(x + s * 0.14D, y + s * 0.46D),
            new OfficePoint(x + s * 0.36D, y + s * 0.46D)
        };
    }

    // The colors of the icons in Excel, read from its PDF export: red, yellow and green, and one dark gray for the
    // quarters. Light green and orange lie between them.
    private static OfficeColor GetFillColor(OfficeConditionalIconKind kind) =>
        kind switch {
            OfficeConditionalIconKind.GreenUpArrow or OfficeConditionalIconKind.GreenCheck or OfficeConditionalIconKind.GreenCircle or OfficeConditionalIconKind.GreenFlag or OfficeConditionalIconKind.RatingFive => OfficeColor.FromRgb(104, 164, 144),
            OfficeConditionalIconKind.LightGreenCircle or OfficeConditionalIconKind.RatingFour => OfficeColor.FromRgb(159, 190, 130),
            OfficeConditionalIconKind.YellowUpArrow or OfficeConditionalIconKind.YellowSideArrow or OfficeConditionalIconKind.YellowDownArrow or OfficeConditionalIconKind.YellowExclamation or OfficeConditionalIconKind.YellowCircle or OfficeConditionalIconKind.YellowFlag or OfficeConditionalIconKind.RatingThree => OfficeColor.FromRgb(234, 194, 130),
            OfficeConditionalIconKind.OrangeCircle or OfficeConditionalIconKind.RatingTwo => OfficeColor.FromRgb(226, 140, 82),
            OfficeConditionalIconKind.QuarterEmpty or OfficeConditionalIconKind.QuarterOne or OfficeConditionalIconKind.QuarterTwo or OfficeConditionalIconKind.QuarterThree or OfficeConditionalIconKind.QuarterFull => QuarterColor,
            _ => OfficeColor.FromRgb(214, 85, 50)
        };

    private static OfficeColor GetStrokeColor(OfficeConditionalIconKind kind) =>
        kind switch {
            OfficeConditionalIconKind.GreenUpArrow or OfficeConditionalIconKind.GreenCheck or OfficeConditionalIconKind.GreenCircle or OfficeConditionalIconKind.GreenFlag or OfficeConditionalIconKind.RatingFive => OfficeColor.FromRgb(87, 146, 127),
            OfficeConditionalIconKind.LightGreenCircle or OfficeConditionalIconKind.RatingFour => OfficeColor.FromRgb(125, 155, 97),
            OfficeConditionalIconKind.YellowUpArrow or OfficeConditionalIconKind.YellowSideArrow or OfficeConditionalIconKind.YellowDownArrow or OfficeConditionalIconKind.YellowExclamation or OfficeConditionalIconKind.YellowCircle or OfficeConditionalIconKind.YellowFlag or OfficeConditionalIconKind.RatingThree => OfficeColor.FromRgb(173, 136, 54),
            OfficeConditionalIconKind.OrangeCircle or OfficeConditionalIconKind.RatingTwo => OfficeColor.FromRgb(170, 97, 43),
            OfficeConditionalIconKind.QuarterEmpty or OfficeConditionalIconKind.QuarterOne or OfficeConditionalIconKind.QuarterTwo or OfficeConditionalIconKind.QuarterThree or OfficeConditionalIconKind.QuarterFull => QuarterColor,
            _ => OfficeColor.FromRgb(165, 59, 30)
        };

    private static readonly OfficeColor QuarterColor = OfficeColor.FromRgb(80, 80, 80);
}
