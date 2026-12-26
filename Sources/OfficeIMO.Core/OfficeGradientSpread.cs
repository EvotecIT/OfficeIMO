namespace OfficeIMO.Drawing;

/// <summary>One stop of a gradient whose repetitions have been written out, at any position along its axis.</summary>
internal readonly struct OfficeExpandedGradientStop {
    internal OfficeExpandedGradientStop(double position, OfficeColor color) {
        Position = position;
        Color = color;
    }

    internal double Position { get; }
    internal OfficeColor Color { get; }
}

/// <summary>Writes the repetitions of a gradient out as stops, for painters that only extend the end colors.</summary>
internal static class OfficeGradientSpread {
    /// <summary>
    /// Returns the stops that paint the axis from <paramref name="minimum"/> to <paramref name="maximum"/>, where 0 and 1
    /// are the ends of <paramref name="stops"/>. Returns null when that takes more than <paramref name="maximumStops"/>.
    /// </summary>
    internal static List<OfficeExpandedGradientStop>? Expand(IReadOnlyList<OfficeGradientStop> stops, OfficeGradientSpreadMode mode,
        double minimum, double maximum, OfficeGradientColorInterpolation interpolation, bool interpolateAlphaSeparately, int maximumStops) {
        var expanded = new List<OfficeExpandedGradientStop> {
            new OfficeExpandedGradientStop(minimum, Evaluate(stops, mode, minimum, interpolation, interpolateAlphaSeparately))
        };
        if (mode == OfficeGradientSpreadMode.Pad) {
            AddCycle(stops, 0D, reverse: false, minimum, maximum, expanded);
        } else {
            double cycleDivisor = mode == OfficeGradientSpreadMode.Reflect ? 2D : 1D;
            double firstCycleValue = Math.Floor(minimum / cycleDivisor) - 1D;
            double lastCycleValue = Math.Ceiling(maximum / cycleDivisor) + 1D;
            if (firstCycleValue < int.MinValue || lastCycleValue > int.MaxValue) return null;
            // Wider than the limits above, so the loop ends when the last cycle is int.MaxValue.
            long firstCycle = (long)firstCycleValue;
            long lastCycle = (long)lastCycleValue;
            if (lastCycle - firstCycle > maximumStops) return null;
            for (long cycle = firstCycle; cycle <= lastCycle; cycle++) {
                if (mode == OfficeGradientSpreadMode.Repeat) {
                    AddCycle(stops, cycle, reverse: false, minimum, maximum, expanded);
                } else {
                    AddCycle(stops, cycle * 2D, reverse: false, minimum, maximum, expanded);
                    AddCycle(stops, (cycle * 2D) + 1D, reverse: true, minimum, maximum, expanded);
                }
                if (expanded.Count > maximumStops) return null;
            }
        }
        expanded.Add(new OfficeExpandedGradientStop(maximum, Evaluate(stops, mode, maximum, interpolation, interpolateAlphaSeparately)));
        return expanded.Count > maximumStops ? null : expanded.OrderBy(stop => stop.Position).ToList();
    }

    internal static void AddCycle(IReadOnlyList<OfficeGradientStop> stops, double cycleStart, bool reverse, double minimum, double maximum,
        ICollection<OfficeExpandedGradientStop> expanded) {
        for (int index = 0; index < stops.Count; index++) {
            OfficeGradientStop stop = stops[reverse ? stops.Count - 1 - index : index];
            double position = cycleStart + (reverse ? 1D - stop.Offset : stop.Offset);
            if (position >= minimum && position <= maximum) expanded.Add(new OfficeExpandedGradientStop(position, stop.Color));
        }
    }

    private static OfficeColor Evaluate(IReadOnlyList<OfficeGradientStop> stops, OfficeGradientSpreadMode mode, double ratio,
        OfficeGradientColorInterpolation interpolation, bool interpolateAlphaSeparately) {
        double mapped = ratio;
        if (mode == OfficeGradientSpreadMode.Repeat) {
            mapped = ratio - Math.Floor(ratio);
        } else if (mode == OfficeGradientSpreadMode.Reflect) {
            mapped = ratio % 2D;
            if (mapped < 0D) mapped += 2D;
            if (mapped > 1D) mapped = 2D - mapped;
        }
        if (mapped <= stops[0].Offset) return stops[0].Color;
        for (int index = 1; index < stops.Count; index++) {
            OfficeGradientStop next = stops[index];
            if (mapped > next.Offset) continue;
            OfficeGradientStop previous = stops[index - 1];
            double span = next.Offset - previous.Offset;
            double amount = span <= double.Epsilon ? 0D : (mapped - previous.Offset) / span;
            return OfficeGradientColors.Interpolate(previous.Color, next.Color, amount, interpolation, interpolateAlphaSeparately);
        }
        return stops[stops.Count - 1].Color;
    }
}

public sealed partial class OfficeLinearGradient {
    /// <summary>Creates a gradient that also paints its repetitions across the unit square, or null when it cannot.</summary>
    internal static OfficeLinearGradient? CreateSpread(double x1, double y1, double x2, double y2, IReadOnlyList<OfficeGradientStop> stops,
        OfficeGradientSpreadMode mode, OfficeGradientColorInterpolation interpolation, bool interpolateAlphaSeparately, int maximumStops) {
        if (mode == OfficeGradientSpreadMode.Pad) return CreateImported(x1, y1, x2, y2, stops);
        double dx = x2 - x1;
        double dy = y2 - y1;
        double lengthSquared = (dx * dx) + (dy * dy);
        if (lengthSquared <= 0.000000000001D) return null;
        double minimum = double.PositiveInfinity;
        double maximum = double.NegativeInfinity;
        for (int corner = 0; corner < 4; corner++) {
            double ratio = ((((corner & 1) - x1) * dx) + (((corner >> 1) - y1) * dy)) / lengthSquared;
            minimum = Math.Min(minimum, ratio);
            maximum = Math.Max(maximum, ratio);
        }
        double span = maximum - minimum;
        if (span <= 0.000000000001D) return null;
        List<OfficeExpandedGradientStop>? expanded = OfficeGradientSpread.Expand(stops, mode, minimum, maximum, interpolation,
            interpolateAlphaSeparately, maximumStops);
        return expanded == null ? null : CreateImported(x1 + (dx * minimum), y1 + (dy * minimum), x1 + (dx * maximum), y1 + (dy * maximum),
            expanded.Select(stop => new OfficeGradientStop((stop.Position - minimum) / span, stop.Color)).ToList());
    }
}
