using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>Bounded hatch patterns shared by native chart writers and static renderers.</summary>
public enum OfficeChartHatchPattern {
    /// <summary>Horizontal strokes.</summary>
    Horizontal,
    /// <summary>Vertical strokes.</summary>
    Vertical,
    /// <summary>Strokes rising from left to right.</summary>
    ForwardDiagonal,
    /// <summary>Strokes falling from left to right.</summary>
    BackwardDiagonal,
    /// <summary>Horizontal and vertical strokes.</summary>
    Cross,
    /// <summary>Crossing diagonal strokes.</summary>
    DiagonalCross,
    /// <summary>Widely spaced strokes rising from left to right.</summary>
    WideForwardDiagonal
}

/// <summary>
/// Immutable point appearance. Unspecified properties inherit the chart appearance;
/// explicit no-fill and hidden outlines are distinct from inheritance.
/// </summary>
public sealed class OfficeChartPointStyle {
    /// <summary>Creates a point style with optional solid fill, hatch, or outline overrides.</summary>
    /// <param name="fillColor">Solid fill, or the hatch background. Null inherits the point colour for solid fills and uses white for hatches.</param>
    /// <param name="noFill">Suppress the fill instead of inheriting a colour.</param>
    /// <param name="hatch">Optional hatch; its strokes are clipped to the point geometry.</param>
    /// <param name="hatchColor">Hatch stroke colour; required when a hatch is specified.</param>
    /// <param name="outlineColor">Optional outline colour.</param>
    /// <param name="outlineWidth">Optional finite positive outline width, at most 1584 points (the DrawingML limit).</param>
    /// <param name="showOutline">Null inherits, false removes the outline, true enables it.</param>
    /// <param name="outlineJoin">Optional outline corner join.</param>
    public OfficeChartPointStyle(OfficeColor? fillColor = null, bool noFill = false,
        OfficeChartHatchPattern? hatch = null, OfficeColor? hatchColor = null,
        OfficeColor? outlineColor = null, OfficeLength? outlineWidth = null, bool? showOutline = null,
        OfficeStrokeLineJoin? outlineJoin = null) {
        if (noFill && (fillColor.HasValue || hatch.HasValue))
            throw new ArgumentException("No-fill cannot be combined with a solid or hatch fill.", nameof(noFill));
        if (hatch.HasValue != hatchColor.HasValue)
            throw new ArgumentException("A hatch and its stroke colour must be specified together.", nameof(hatchColor));
        if (hatch.HasValue && !Enum.IsDefined(typeof(OfficeChartHatchPattern), hatch.Value))
            throw new ArgumentOutOfRangeException(nameof(hatch));
        if (outlineJoin.HasValue && !Enum.IsDefined(typeof(OfficeStrokeLineJoin), outlineJoin.Value))
            throw new ArgumentOutOfRangeException(nameof(outlineJoin));
        OfficeChartStyleBounds.ValidateLineWidth(outlineWidth, nameof(outlineWidth));
        FillColor = fillColor ?? (hatch.HasValue ? OfficeColor.White : (OfficeColor?)null);
        NoFill = noFill;
        Hatch = hatch;
        HatchColor = hatchColor;
        OutlineColor = outlineColor;
        OutlineWidth = outlineWidth;
        ShowOutline = showOutline;
        OutlineJoin = outlineJoin;
        if (hatch.HasValue) Fill = new OfficeChartPatternFill(OfficeChartPatternFill.ToPreset(hatch.Value), hatchColor!.Value, FillColor!.Value);
    }

    /// <summary>Solid fill or hatch background override.</summary>
    public OfficeColor? FillColor { get; }
    /// <summary>Whether the point has explicitly no fill.</summary>
    public bool NoFill { get; }
    /// <summary>Optional bounded hatch pattern.</summary>
    public OfficeChartHatchPattern? Hatch { get; }
    /// <summary>Hatch stroke colour.</summary>
    public OfficeColor? HatchColor { get; }
    /// <summary>Optional outline colour.</summary>
    public OfficeColor? OutlineColor { get; }
    /// <summary>Optional physical outline width.</summary>
    public OfficeLength? OutlineWidth { get; }
    /// <summary>Outline visibility override; null inherits.</summary>
    public bool? ShowOutline { get; }
    /// <summary>Optional outline corner join.</summary>
    public OfficeStrokeLineJoin? OutlineJoin { get; }
    /// <summary>Optional ending of open outlines such as line and scatter series; null draws flat ends.</summary>
    public OfficeStrokeLineCap? OutlineCap { get; private set; }

    /// <summary>Returns a copy whose open outlines end with <paramref name="cap"/>.</summary>
    /// <param name="cap">Line ending, or null for flat ends.</param>
    public OfficeChartPointStyle WithOutlineCap(OfficeStrokeLineCap? cap) {
        if (cap.HasValue && !Enum.IsDefined(typeof(OfficeStrokeLineCap), cap.Value))
            throw new ArgumentOutOfRangeException(nameof(cap));
        var copy = (OfficeChartPointStyle)MemberwiseClone();
        copy.OutlineCap = cap;
        return copy;
    }

    /// <summary>The shadow and bevel read from a file; null inherits those of the series.</summary>
    internal OfficeChartEffects? Effects { get; private set; }

    internal OfficeChartPointStyle WithEffects(OfficeChartEffects? effects) {
        if (Equals(effects, Effects)) return this;
        var copy = (OfficeChartPointStyle)MemberwiseClone();
        copy.Effects = effects;
        return copy;
    }

    /// <summary>The style of a legend key, which Office draws without a shadow.</summary>
    internal OfficeChartPointStyle WithoutShadow() => Effects?.Shadow == null ? this : WithEffects(Effects with { Shadow = null });

    /// <summary>The pattern, path gradient or picture that fills the shape, also for <see cref="Hatch"/>.</summary>
    internal OfficeChartFill? Fill { get; private set; }

    /// <summary>Whether the shape has a pattern, a gradient or a picture instead of one color.</summary>
    internal bool HasDrawnFill => Fill != null || FillGradient != null;

    internal static OfficeChartPointStyle CreateFilled(OfficeChartFill fill, OfficeColor? outlineColor = null, OfficeLength? outlineWidth = null, bool? showOutline = null,
        OfficeStrokeLineJoin? outlineJoin = null) {
        var pattern = fill as OfficeChartPatternFill;
        OfficeChartHatchPattern? hatch = pattern?.Hatch;
        return new(fill.Color, hatch: hatch, hatchColor: hatch.HasValue ? pattern!.Foreground : null, outlineColor: outlineColor, outlineWidth: outlineWidth,
            showOutline: showOutline, outlineJoin: outlineJoin) { Fill = fill };
    }

    /// <summary>This style with the fill of a negative bar that Office inverts: a pattern swaps its colors and a gradient turns around.</summary>
    internal OfficeChartPointStyle InvertFill() {
        OfficeChartPointStyle inverted = Fill != null
            ? CreateFilled(Fill.Invert(), OutlineColor, OutlineWidth, ShowOutline, OutlineJoin)
            : CreateGradient(Reverse(FillGradient!.Stops), FillGradientAngle, OutlineColor, OutlineWidth, ShowOutline, OutlineJoin, FillGradientScaled);
        inverted.OutlineCap = OutlineCap;
        inverted.Effects = Effects;
        return inverted;
    }

    internal static IReadOnlyList<OfficeGradientStop> Reverse(IReadOnlyList<OfficeGradientStop> stops) =>
        stops.Reverse().Select(stop => new OfficeGradientStop(1D - stop.Offset, stop.Color)).ToArray();

    /// <summary>Linear gradient read from a native fill, whose first colour is <see cref="FillColor"/>.</summary>
    internal OfficeLinearGradient? FillGradient { get; private set; }

    /// <summary>The native angle of <see cref="FillGradient"/> in degrees.</summary>
    internal double FillGradientAngle { get; private set; }

    /// <summary>Whether the native angle follows the shape's proportions.</summary>
    internal bool FillGradientScaled { get; private set; }

    internal static OfficeChartPointStyle CreateGradient(IReadOnlyList<OfficeGradientStop> stops, double degrees,
        OfficeColor? outlineColor, OfficeLength? outlineWidth, bool? showOutline, OfficeStrokeLineJoin? outlineJoin, bool scaled = false) =>
        new(stops[0].Color, outlineColor: outlineColor, outlineWidth: outlineWidth, showOutline: showOutline, outlineJoin: outlineJoin) {
            FillGradient = OfficeLinearGradient.FromAngle(stops, degrees),
            FillGradientAngle = degrees,
            FillGradientScaled = scaled
        };

    /// <summary>The gradient for a shape of the given size. As in Office, it runs from corner to corner, and an angle
    /// that is not scaled stays the same whatever the shape's proportions.</summary>
    internal OfficeLinearGradient? GetFillGradient(double width, double height) {
        if (FillGradient == null || !(width > 0D) || !(height > 0D)) return FillGradient;
        double radians = FillGradientAngle * Math.PI / 180D;
        double x = Math.Cos(radians) * (FillGradientScaled ? 1D : width), y = Math.Sin(radians) * (FillGradientScaled ? 1D : height);
        double length = Math.Sqrt(x * x + y * y);
        x /= length;
        y /= length;
        double half = (Math.Abs(x) + Math.Abs(y)) / 2D;
        return OfficeLinearGradient.CreateImported(Round(0.5D - x * half), Round(0.5D - y * half), Round(0.5D + x * half), Round(0.5D + y * half),
            FillGradient.Stops);

        static double Round(double value) => Math.Round(value, 12);
    }

    /// <summary>Returns the fill of this style without its outline, or with an inherited one when <paramref name="showOutline"/> is null.</summary>
    internal OfficeChartPointStyle FillOnly(bool? showOutline = false) =>
        new(FillColor, NoFill, Hatch, HatchColor, showOutline: showOutline) {
            FillGradient = FillGradient, FillGradientAngle = FillGradientAngle, FillGradientScaled = FillGradientScaled, Effects = Effects, Fill = Fill
        };

    /// <summary>Combines point overrides with series paint without turning an inherited fill into no-fill.</summary>
    internal static OfficeChartPointStyle? Inherit(OfficeChartPointStyle? point, OfficeChartPointStyle? series) {
        if (point == null) return series;
        if (series == null) return point;
        bool hasFill = point.NoFill || point.FillColor.HasValue || point.Fill != null;
        OfficeChartPointStyle fill = hasFill ? point : series;
        return new OfficeChartPointStyle(hasFill ? point.FillColor : series.FillColor,
            hasFill ? point.NoFill : series.NoFill,
            hasFill ? point.Hatch : series.Hatch, hasFill ? point.HatchColor : series.HatchColor,
            point.OutlineColor ?? series.OutlineColor, point.OutlineWidth ?? series.OutlineWidth,
            point.ShowOutline ?? series.ShowOutline, point.OutlineJoin ?? series.OutlineJoin) {
            Fill = fill.Fill,
            FillGradient = fill.FillGradient,
            FillGradientAngle = fill.FillGradientAngle,
            FillGradientScaled = fill.FillGradientScaled,
            Effects = point.Effects ?? series.Effects
        }.WithOutlineCap(point.OutlineCap ?? series.OutlineCap);
    }

}
