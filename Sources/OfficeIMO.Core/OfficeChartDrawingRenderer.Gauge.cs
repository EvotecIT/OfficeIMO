using System.Globalization;

namespace OfficeIMO.Drawing;

internal readonly record struct OfficeGaugeReading(string Category, int Count, double? Target);

public static partial class OfficeChartDrawingRenderer {
    private const double GaugeHeadingHeight = 42D;
    private const double GaugeNormalCellWidth = 58D;
    private const double GaugeNormalCellHeight = 46D;

    private static int GaugeColumns(int count, double width, double plotHeight) {
        int best = 1;
        double bestDiameter = 0;
        int maxColumns = (int)Math.Min(count, Math.Ceiling(width));
        for (int columns = 1; columns <= maxColumns; columns++) {
            double cellWidth = width / columns;
            double cellHeight = plotHeight / Math.Ceiling((double)count / columns);
            double diameter = 2D * GaugeRadius(cellWidth, cellHeight, GaugeCellScale(cellWidth, cellHeight));
            if (diameter <= bestDiameter) continue;
            bestDiameter = diameter;
            best = columns;
        }
        return best;
    }

    /// <summary>Lays out all group readings inside the authored chart box with a common numeric scale.</summary>
    internal static OfficeDrawing RenderGauge(string title, double width, double height,
        IReadOnlyList<OfficeGaugeReading> readings, OfficeChartStyle style, CultureInfo culture,
        CancellationToken token) {
        double headingScale = Math.Min(1, Math.Min(width / GaugeNormalCellWidth, height / 150));
        double headingHeight = GaugeHeadingHeight * headingScale;
        var drawing = new OfficeDrawing(width, height);
        AddChartText(drawing, title, 0, 0, width, 16 * headingScale, 11 * headingScale, style.TextColor,
            OfficeTextAlignment.Center, style, fontStyle: OfficeFontStyle.Bold);
        if (readings.Count == 0) return drawing;

        double minimum = 0;
        double maximum = 0;
        foreach (var reading in readings) {
            token.ThrowIfCancellationRequested();
            maximum = Math.Max(maximum, reading.Count);
            if (reading.Target is not double target) continue;
            minimum = Math.Min(minimum, target);
            maximum = Math.Max(maximum, target);
        }
        if (maximum == minimum) maximum = 1;
        // Normalize before subtraction so that opposite extremes cannot overflow the scale.
        double unit = Math.Max(Math.Abs(minimum), maximum);
        double start = minimum / unit;
        double range = maximum / unit - start;
        double Fraction(double value) => (value / unit - start) / range;

        var countColor = OfficeColor.FromRgb(25, 88, 160);
        var targetColor = OfficeColor.FromRgb(176, 67, 24);
        AddHeading("Count", 0, 17, width / 2, countColor);
        AddHeading("Target", width / 2, 17, width / 2, targetColor);
        AddHeading($"{minimum.ToString("G4", culture)} – {maximum.ToString("G4", culture)}", 0, 28, width, style.MutedTextColor);

        double plotHeight = height - headingHeight;
        int columns = GaugeColumns(readings.Count, width, plotHeight);
        double cellWidth = width / columns;
        double cellHeight = plotHeight / Math.Ceiling((double)readings.Count / columns);
        double cellScale = GaugeCellScale(cellWidth, cellHeight);
        double radius = GaugeRadius(cellWidth, cellHeight, cellScale);
        double labelHeight = 11 * cellScale;
        double labelSize = 8 * cellScale;
        for (int index = 0; index < readings.Count; index++) {
            token.ThrowIfCancellationRequested();
            var reading = readings[index];
            double left = index % columns * cellWidth;
            double top = headingHeight + index / columns * cellHeight;
            double axis = top + cellHeight - 25 * cellScale;
            var center = new OfficePoint(left + cellWidth / 2, axis);
            DrawGaugeDial(drawing, center, radius, cellScale, Fraction(reading.Count),
                reading.Target is double target ? Fraction(target) : null, style.MutedTextColor, countColor, targetColor);
            AddChartText(drawing, reading.Category, left + 2 * cellScale, axis + cellScale, cellWidth - 4 * cellScale,
                labelHeight, labelSize, style.TextColor, OfficeTextAlignment.Center, style);
            AddChartText(drawing, reading.Count.ToString(culture), left + 2 * cellScale, axis + 12 * cellScale,
                cellWidth / 2 - 3 * cellScale, labelHeight, labelSize, countColor, OfficeTextAlignment.Center, style);
            AddChartText(drawing, reading.Target?.ToString("G5", culture) ?? "—", left + cellWidth / 2 + cellScale,
                axis + 12 * cellScale, cellWidth / 2 - 3 * cellScale, labelHeight, labelSize, targetColor,
                OfficeTextAlignment.Center, style);
        }
        return drawing;

        void AddHeading(string text, double left, double top, double labelWidth, OfficeColor color) =>
            AddChartText(drawing, text, left, top * headingScale, labelWidth, 11 * headingScale, 8 * headingScale,
                color, OfficeTextAlignment.Center, style);
    }

    private static double GaugeCellScale(double width, double height) =>
        Math.Min(1, Math.Min(width / GaugeNormalCellWidth, height / GaugeNormalCellHeight));

    private static double GaugeRadius(double width, double height, double scale) =>
        Math.Min(width / 2 - 6 * scale, height - 29 * scale);

    private static void DrawGaugeDial(OfficeDrawing drawing, OfficePoint center, double radius, double scale, double count, double? target,
        OfficeColor scaleColor, OfficeColor countColor, OfficeColor targetColor) {
        var arc = new OfficePoint[25];
        for (int i = 0; i < arc.Length; i++) arc[i] = Point(i / 24D, radius);
        AddPointLine(drawing, arc, scaleColor, .85 * scale);
        for (int tick = 0; tick <= 4; tick++) {
            double fraction = tick / 4D;
            AddPointLine(drawing, [Point(fraction, radius), Point(fraction, radius - 3 * scale)], scaleColor, .85 * scale);
        }
        AddPointLine(drawing, [center, Point(count, radius * .72)], countColor, 1.65 * scale);
        if (target is double fractionOfScale) {
            // A marker on the rim remains distinct even when the pointer has the same value.
            AddPointLine(drawing, [Point(fractionOfScale, radius - 4 * scale), Point(fractionOfScale, radius + scale)], targetColor, 2.4 * scale);
        }
        AddShape(drawing, OfficeShape.Ellipse(3 * scale, 3 * scale), center.X - 1.5 * scale, center.Y - 1.5 * scale, countColor, null, 0);

        OfficePoint Point(double fraction, double distance) {
            double angle = Math.PI * (1 - fraction);
            return new OfficePoint(center.X + Math.Cos(angle) * distance, center.Y - Math.Sin(angle) * distance);
        }
    }
}
