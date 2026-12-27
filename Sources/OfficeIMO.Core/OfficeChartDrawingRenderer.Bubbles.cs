namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private static void AddBubbleMarker(OfficeDrawing drawing, OfficeSeries series,
        int pointIndex, OfficePoint center, double maximumBubbleSize,
        double maximumDiameter, OfficeChartBubbleSizeMode sizeMode,
        OfficeColor color, bool showNegative, bool spherical) {
        double diameter = GetBubbleDiameter(series, pointIndex, maximumBubbleSize, maximumDiameter, sizeMode, showNegative);
        if (diameter <= 0D) {
            return;
        }
        if (series.BubbleSizes![pointIndex] < 0D) {
            AddShape(drawing, OfficeShape.Ellipse(diameter, diameter), center.X - diameter / 2D, center.Y - diameter / 2D,
                OfficeColor.White, OfficeColor.Black, 0.75D);
            return;
        }
        double outlineWidth = series.ShowMarkerOutline
            ? series.MarkerOutlineWidth?.ToPoints() ?? 1D
            : 0D;
        OfficeColor? outlineColor = series.ShowMarkerOutline
            ? series.MarkerOutlineColor ?? color
            : null;
        AddStyledPointShape(drawing, OfficeShape.Ellipse(diameter, diameter),
            center.X - diameter / 2D, center.Y - diameter / 2D,
            color, GetPointStyle(series, pointIndex), outlineColor, outlineWidth, spherical);
    }

    // The light on a sphere, from its brightest spot outwards in radii of the sphere: how much of its colour is left and how much
    // white is added. Measured on a grey, a red and a blue sphere of PowerPoint.
    private static readonly (double Distance, double Colour, double White)[] SphereLight = {
        (0D, 1D, 0.6D), (0.2D, 1D, 0.45D), (0.4D, 1D, 0.13D), (0.55D, 0.98D, 0D), (0.7D, 0.87D, 0D),
        (0.86D, 0.7D, 0D), (1D, 0.57D, 0D), (1.15D, 0.45D, 0D), (1.4D, 0.27D, 0D)
    };

    private static OfficeRadialGradient CreateSphereGradient(OfficeColor color) {
        double reach = SphereLight[SphereLight.Length - 1].Distance;
        return new OfficeRadialGradient(0.41D, 0.33D, 0D, 0.41D, 0.33D, reach / 2D, SphereLight.Select(light => {
            byte Shade(byte part) => (byte)Math.Round(part * light.Colour + (255D - part * light.Colour) * light.White);
            return new OfficeGradientStop(light.Distance / reach, OfficeColor.FromRgba(Shade(color.R), Shade(color.G), Shade(color.B), color.A));
        }).ToArray());
    }

    /// <summary>The diameter of a bubble, or zero when the point has none.</summary>
    private static double GetBubbleDiameter(OfficeSeries series, int pointIndex, double maximumBubbleSize,
        double maximumDiameter, OfficeChartBubbleSizeMode sizeMode, bool showNegative) {
        if (series.BubbleSizes == null || pointIndex < 0 || pointIndex >= series.BubbleSizes.Count || maximumBubbleSize <= 0D) return 0D;
        double size = showNegative ? Math.Abs(series.BubbleSizes[pointIndex]) : series.BubbleSizes[pointIndex];
        if (!(size > 0D)) return 0D;
        double ratio = Math.Min(1D, size / maximumBubbleSize);
        return maximumDiameter * (sizeMode == OfficeChartBubbleSizeMode.Width ? ratio : Math.Sqrt(ratio));
    }

    // Office's labels stand this far from a bubble.
    private const double BubbleLabelDistance = 5.5D;

    /// <summary>Draws the label of a bubble the way Office places it: to its right unless another side is stored.</summary>
    private static void AddBubbleDataLabel(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartLayout layout,
        OfficeChartStyle style, string category, OfficeSeries series, OfficePoint center, double radius, int seriesIndex, int pointIndex, OfficeColor pointColor) {
        if (radius <= 0D || CreateOfficeLabel(drawing, snapshot, layout, style, series, seriesIndex, pointIndex, category, pointColor, OfficeChartType.Bubble) is not { } label) return;
        PlaceBesidePoint(drawing, label, center, radius + BubbleLabelDistance, label.Layout.DataLabelPosition);
    }

    // Office keys a bubble series by a small bubble.
    private static void AddBubbleKey(OfficeDrawing drawing, double left, double centerY, double size, OfficeColor color, OfficeChartPointStyle? style) =>
        AddStyledPointShape(drawing, OfficeShape.Ellipse(size, size), left, centerY - size / 2D, color, style?.WithoutShadow(), null, 0D);

    private static double GetMaximumBubbleDiameter(double plotWidth,
        double plotHeight, double bubbleScalePercent) {
        if (bubbleScalePercent <= 0D) {
            return 0D;
        }

        double shortestSide = Math.Min(plotWidth, plotHeight);
        double defaultDiameter = Math.Max(12D,
            Math.Min(42D, shortestSide * 0.16D));
        return Math.Min(shortestSide * 0.8D,
            defaultDiameter * bubbleScalePercent / 100D);
    }

    private static double GetBubbleMaximumDiameter(OfficeChartSnapshot snapshot,
        double plotWidth, double plotHeight) =>
        GetMaximumBubbleSize(snapshot.Data.Series, showNegative: false) > 0D
            ? GetMaximumBubbleDiameter(plotWidth, plotHeight,
                snapshot.BubbleScalePercent)
            : 0D;

    // Office leaves this much of the chart free beside the title and the legend, and a little more beside the plot.
    private const double OfficeBubbleMargin = 10.5D;
    private const double OfficeBubblePlotMargin = 22.2D;

    // Office keeps this much more height for a title and a legend above or below than this renderer does.
    private const double OfficeTitleExtraHeight = 3D;
    private const double OfficeLegendExtraHeight = 2D;

    /// <summary>Sizes the largest bubble of a chart read from a file by the shorter side left beside its title and legend,
    /// and widens the automatic axes by its radius.</summary>
    private static OfficeChartPlotDetails WithOfficeBubbles(OfficeChartPlotDetails details, OfficeChartSnapshot snapshot, double width, double height) {
        if (!GetRenderableScatterSeries(snapshot).Any(item => item.Series.BubbleSizes != null)) return details;
        double side = Math.Min(width, height);
        // A small chart keeps visible bubbles.
        double available = Math.Max(side / 2D, side - OfficeBubbleMargin);
        double diameter = available * 3D * snapshot.BubbleScalePercent / (3D * snapshot.BubbleScalePercent + 1000D);
        double plot = Math.Max(side / 2D, side - OfficeBubblePlotMargin);
        return details with { BubbleDiameter = diameter, BubbleAxisMargin = diameter / 2D / Math.Max(1D, plot - diameter) };
    }

    private static void GetBubblePlotPadding(
        OfficeChartSnapshot snapshot, double maximumBubbleDiameter,
        double plotWidth, double plotHeight,
        out double horizontalPadding, out double verticalPadding) {
        // The axes of a chart read from a file reach past the bubbles instead.
        double requestedPadding = maximumBubbleDiameter > 0D && snapshot.Layout.PlotDetails?.OfficeAxisSteps != true
            ? maximumBubbleDiameter / 2D +
              GetMaximumBubbleOutlineWidth(snapshot.Data.Series) / 2D
            : 0D;
        horizontalPadding = Math.Min(
            requestedPadding, Math.Max(0D, (plotWidth - 1D) / 2D));
        verticalPadding = Math.Min(
            requestedPadding, Math.Max(0D, (plotHeight - 1D) / 2D));
    }

    private static double GetMaximumBubbleOutlineWidth(
        IReadOnlyList<OfficeSeries> series) {
        double maximum = 0D;
        for (int seriesIndex = 0; seriesIndex < series.Count; seriesIndex++) {
            OfficeSeries item = series[seriesIndex];
            if (item.BubbleSizes == null) continue;
            for (int pointIndex = 0; pointIndex < item.BubbleSizes.Count; pointIndex++) {
                if (item.BubbleSizes[pointIndex] <= 0D) continue;
                var paint = GetPointStyle(item, pointIndex);
                bool visible = paint?.ShowOutline ?? item.ShowMarkerOutline;
                if (visible) maximum = Math.Max(maximum, paint?.OutlineWidth?.ToPoints() ?? item.MarkerOutlineWidth?.ToPoints() ?? 1D);
            }
        }
        return maximum;
    }

    private static double GetMaximumBubbleSize(
        System.Collections.Generic.IReadOnlyList<OfficeSeries> series, bool showNegative) {
        double maximum = 0D;
        for (int seriesIndex = 0; seriesIndex < series.Count; seriesIndex++) {
            OfficeSeries item = series[seriesIndex];
            foreach (IReadOnlyList<double>? sizes in new[] { item.BubbleSizes, item.UnpairedBubbleSizes }) {
                if (sizes == null) continue;
                for (int pointIndex = 0; pointIndex < sizes.Count; pointIndex++)
                    maximum = Math.Max(maximum, showNegative ? Math.Abs(sizes[pointIndex]) : sizes[pointIndex]);
            }
        }
        return maximum;
    }
}
