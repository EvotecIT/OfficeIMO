namespace OfficeIMO.Drawing;

/// <summary>Creates backend-neutral horizontal text-decoration paint at an explicit thickness.</summary>
internal static class OfficeTextDecorationGeometry {
    private const int MaximumSegments = 65536;

    /// <summary>
    /// Creates a local vector band with the supplied advance, thickness, pattern and color.
    /// The caller owns baseline positioning and clipping. Pattern work is bounded to 65,536 segments.
    /// </summary>
    public static OfficeShape CreateHorizontalBand(double width, double thickness,
        OfficeTextDecorationStyle style, OfficeColor color) => CreateHorizontalBand(width, thickness, style, color, gaps: null)!;

    /// <summary>
    /// Creates a band that leaves out the horizontal ranges of <paramref name="gaps"/>, which are in order and don't overlap.
    /// Returns null when nothing of the band is left.
    /// </summary>
    internal static OfficeShape? CreateHorizontalBand(double width, double thickness,
        OfficeTextDecorationStyle style, OfficeColor color, IReadOnlyList<(double Start, double End)>? gaps) {
        int commandCount = GetCommandCount(width, thickness, style);
        thickness *= OfficeTextDecorationStyles.ThicknessScale(style);
        style = OfficeTextDecorationStyles.Pattern(style);
        double height = style == OfficeTextDecorationStyle.Double || style == OfficeTextDecorationStyle.Wavy ? thickness * 3D : thickness;
        var commands = new List<OfficePathCommand>(commandCount);
        if (style == OfficeTextDecorationStyle.Single || style == OfficeTextDecorationStyle.Double) {
            int gap = 0;
            Rectangle(commands, gaps, ref gap, 0D, 0D, width, thickness);
            gap = 0;
            if (style == OfficeTextDecorationStyle.Double) Rectangle(commands, gaps, ref gap, 0D, thickness * 2D, width, thickness);
        } else {
            double period = PatternPeriod(thickness, style);
            int count = (int)Math.Ceiling(width / period), nextGap = 0;
            for (int index = 0; index < count; index++) {
                double x = index * period;
                if (style == OfficeTextDecorationStyle.Wavy) {
                    // Closed ribbon, rather than a backend-dependent stroke/cap convention.
                    double end = Math.Min(width, x + period);
                    double middle = (x + end) / 2D;
                    // A curve is left out as a whole, by its center.
                    if (IsInGap(gaps, ref nextGap, middle)) continue;
                    commands.Add(OfficePathCommand.MoveTo(x, thickness));
                    commands.Add(OfficePathCommand.QuadraticBezierTo((x + middle) / 2D, 0D, middle, thickness));
                    commands.Add(OfficePathCommand.QuadraticBezierTo((middle + end) / 2D, thickness * 2D, end, thickness));
                    commands.Add(OfficePathCommand.LineTo(end, thickness * 2D));
                    commands.Add(OfficePathCommand.QuadraticBezierTo((middle + end) / 2D, thickness * 3D, middle, thickness * 2D));
                    commands.Add(OfficePathCommand.QuadraticBezierTo((x + middle) / 2D, thickness, x, thickness * 2D));
                    commands.Add(OfficePathCommand.Close());
                } else Rectangle(commands, gaps, ref nextGap, x, 0D, Math.Min(width - x, thickness * (style == OfficeTextDecorationStyle.Dashed ? 3D : 1D)), thickness);
            }
        }
        if (commands.Count == 0) return null;
        OfficeShape band = OfficeShape.Path(width, height, commands);
        band.FillColor = color;
        band.StrokeColor = null;
        return band;
    }

    // Lets layout owners reserve their operation budget before materializing vector commands.
    internal static int GetCommandCount(double width, double thickness, OfficeTextDecorationStyle style) {
        if (double.IsNaN(width) || double.IsInfinity(width) || width <= 0D)
            throw new ArgumentOutOfRangeException(nameof(width));
        if (double.IsNaN(thickness) || double.IsInfinity(thickness) || thickness <= 0D)
            throw new ArgumentOutOfRangeException(nameof(thickness));
        if (!OfficeTextDecorationStyles.IsDefined(style) || style == OfficeTextDecorationStyle.None || style == OfficeTextDecorationStyle.Words)
            throw new ArgumentOutOfRangeException(nameof(style));
        thickness *= OfficeTextDecorationStyles.ThicknessScale(style);
        style = OfficeTextDecorationStyles.Pattern(style);
        double height = style == OfficeTextDecorationStyle.Double || style == OfficeTextDecorationStyle.Wavy ? thickness * 3D : thickness;
        if (double.IsInfinity(height) || double.IsInfinity(thickness * 6D))
            throw new ArgumentOutOfRangeException(nameof(thickness));
        if (style == OfficeTextDecorationStyle.Single) return 5;
        if (style == OfficeTextDecorationStyle.Double) return 10;
        double count = Math.Ceiling(width / PatternPeriod(thickness, style));
        if (count > MaximumSegments) throw new ArgumentOutOfRangeException(nameof(width), "Decoration pattern exceeds its segment budget.");
        return (int)count * (style == OfficeTextDecorationStyle.Wavy ? 7 : 5);
    }

    /// <summary>
    /// The width at which an owner can cut a longer band into several, each within the segment budget.
    /// It is a whole number of patterns, so the pattern goes on across the cuts.
    /// </summary>
    internal static double GetMaximumBandWidth(double thickness, OfficeTextDecorationStyle style) {
        OfficeTextDecorationStyle pattern = OfficeTextDecorationStyles.Pattern(style);
        // One pattern less than the budget, as dividing the width again can round up.
        return pattern is OfficeTextDecorationStyle.Single or OfficeTextDecorationStyle.Double ? double.PositiveInfinity
            : (MaximumSegments - 1) * PatternPeriod(thickness * OfficeTextDecorationStyles.ThicknessScale(style), pattern);
    }

    private static double PatternPeriod(double thickness, OfficeTextDecorationStyle style) =>
        thickness * (style == OfficeTextDecorationStyle.Dashed ? 6D : style == OfficeTextDecorationStyle.Wavy ? 4D : 2D);

    // Pieces are drawn from left to right, so the gaps before one are not looked at again.
    private static bool IsInGap(IReadOnlyList<(double Start, double End)>? gaps, ref int next, double x) {
        while (gaps != null && next < gaps.Count && gaps[next].End < x) next++;
        return gaps != null && next < gaps.Count && gaps[next].Start <= x;
    }

    private static void Rectangle(ICollection<OfficePathCommand> commands, IReadOnlyList<(double Start, double End)>? gaps,
        ref int next, double x, double y, double width, double height) {
        double cursor = x, right = x + width;
        while (gaps != null && next < gaps.Count && gaps[next].Start < right) {
            (double start, double end) = gaps[next];
            if (start > cursor) Rectangle(commands, cursor, y, start - cursor, height);
            cursor = Math.Max(cursor, end);
            // A gap that reaches past this piece also cuts the next one.
            if (end > right) break;
            next++;
        }
        if (cursor < right) Rectangle(commands, cursor, y, right - cursor, height);
    }

    private static void Rectangle(ICollection<OfficePathCommand> commands, double x, double y, double width, double height) {
        commands.Add(OfficePathCommand.MoveTo(x, y));
        commands.Add(OfficePathCommand.LineTo(x + width, y));
        commands.Add(OfficePathCommand.LineTo(x + width, y + height));
        commands.Add(OfficePathCommand.LineTo(x, y + height));
        commands.Add(OfficePathCommand.Close());
    }
}
