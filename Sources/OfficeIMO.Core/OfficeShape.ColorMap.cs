namespace OfficeIMO.Drawing;

public sealed partial class OfficeShape {
    /// <summary>Replaces every colour this shape paints with, including gradient stops, shadow and glow.</summary>
    internal void MapColors(Func<OfficeColor, OfficeColor> map) {
        if (FillColor is { A: > 0 } fill) FillColor = map(fill);
        if (StrokeColor is { A: > 0 } stroke) StrokeColor = map(stroke);
        FillGradient = MapLinear(FillGradient);
        StrokeGradient = MapLinear(StrokeGradient);
        FillRadialGradient = MapRadial(FillRadialGradient);
        StrokeRadialGradient = MapRadial(StrokeRadialGradient);
        if (Shadow is { } shadow) Shadow = new OfficeShadow(map(shadow.Color), shadow.Opacity, shadow.OffsetX, shadow.OffsetY, shadow.BlurRadius);
        if (Glow is { } glow) Glow = new OfficeGlow(map(glow.Color), glow.Opacity, glow.Radius);

        OfficeLinearGradient? MapLinear(OfficeLinearGradient? gradient) => gradient?.WithStops(MapStops(gradient.Stops, map,
            (from, to, ratio) => OfficeGradientColors.Interpolate(from, to, ratio, gradient.ColorInterpolation, gradient.InterpolateAlphaSeparately)));
        OfficeRadialGradient? MapRadial(OfficeRadialGradient? gradient) => gradient?.WithStops(MapStops(gradient.Stops, map,
            (from, to, ratio) => OfficeGradientColors.Interpolate(from, to, ratio, gradient.ColorInterpolation, gradient.InterpolateAlphaSeparately)));
    }

    /// <summary>
    /// Maps the stops, and points between two stops where the mapped colours do not run in a straight line, because a
    /// channel reaches its limit on the way.
    /// </summary>
    private static List<OfficeGradientStop> MapStops(IReadOnlyList<OfficeGradientStop> stops, Func<OfficeColor, OfficeColor> map,
        Func<OfficeColor, OfficeColor, double, OfficeColor> mix) {
        const int parts = 8;
        var mapped = new List<OfficeGradientStop>(stops.Count);
        for (int index = 0; index < stops.Count; index++) {
            OfficeGradientStop stop = stops[index];
            OfficeColor color = map(stop.Color);
            if (index > 0 && stops.Count <= 64 && stop.Offset > stops[index - 1].Offset) {
                OfficeGradientStop previous = stops[index - 1];
                OfficeColor start = mapped[mapped.Count - 1].Color;
                var between = new OfficeGradientStop[parts - 1];
                bool straight = true;
                for (int part = 1; part < parts; part++) {
                    double ratio = part / (double)parts;
                    OfficeColor value = map(mix(previous.Color, stop.Color, ratio)), line = mix(start, color, ratio);
                    straight &= Math.Abs(value.R - line.R) <= 3 && Math.Abs(value.G - line.G) <= 3 && Math.Abs(value.B - line.B) <= 3;
                    between[part - 1] = new OfficeGradientStop(previous.Offset + (stop.Offset - previous.Offset) * ratio, value);
                }
                if (!straight) mapped.AddRange(between);
            }
            mapped.Add(new OfficeGradientStop(stop.Offset, color));
        }
        return mapped;
    }
}
