namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private static void AddBubbleMarker(OfficeDrawing drawing, OfficeSeries series,
        int pointIndex, OfficePoint center, double maximumBubbleSize,
        double maximumDiameter, OfficeChartBubbleSizeMode sizeMode,
        OfficeColor color, bool showNegative) {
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
            color, GetPointStyle(series, pointIndex), outlineColor, outlineWidth);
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

    // Office's label box is at most a fifth of the chart wide, keeps its text 3 points from its sides and 1.5 points
    // from its top and bottom, and stands 5.5 points from the bubble.
    private const double BubbleLabelWidthRatio = 0.2D;
    private const double BubbleLabelSideInset = 3D;
    private const double BubbleLabelTopInset = 1.5D;
    private const double BubbleLabelDistance = 5.5D;

    // A legend key stands before the text of a label with this much room on either side.
    private const double BubbleLabelKeyLead = 3.5D;
    private const double BubbleLabelKeyGap = 5D;

    /// <summary>The own settings of a bubble's label or of all labels of its series; null when it follows the chart or the chart shows no labels.</summary>
    private static OfficeChartLabelSettings? GetBubbleLabelSettings(OfficeChartLayout layout, int seriesIndex, int pointIndex) =>
        !layout.ShowDataLabels || layout.DataLabelOverrides is not { } overrides ? null
            : overrides.TryGetValue((seriesIndex, pointIndex), out OfficeChartLabelSettings? point) ? point
            : overrides.TryGetValue((seriesIndex, null), out OfficeChartLabelSettings? series) ? series : null;

    /// <summary>Draws the label of a bubble the way Office places it: to its right unless another side is stored.</summary>
    private static void AddBubbleDataLabel(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartLayout layout,
        OfficeChartStyle style, string category, OfficeSeries series, OfficePoint center, double radius, int seriesIndex, int pointIndex,
        OfficeColor pointColor, OfficeChartLabelSettings? settings) {
        if (radius <= 0D || !ShouldShowDataLabel(layout, seriesIndex, pointIndex)) return;
        string text = settings?.Text ?? FormatDataLabel(layout, category, series, series.Values[pointIndex], 0D, pointIndex: pointIndex);
        if (string.IsNullOrWhiteSpace(text)) return;
        double fontSize = layout.DataLabelFontSize.ToPoints();
        string fontFamily = string.IsNullOrWhiteSpace(layout.DataLabelFontFamily) ? style.FontFamily : layout.DataLabelFontFamily!;
        OfficeFontStyle fontStyle = layout.DataLabelFontStyle ?? OfficeFontStyle.Regular;
        double Measure(string line) => MeasureChartTextWidth(line, fontFamily, fontSize, fontStyle);
        // A small chart still gets room for a few characters.
        double available = Math.Max(4D * fontSize, drawing.Width * BubbleLabelWidthRatio - 2D * BubbleLabelSideInset);
        string[] lines = text.Replace("\r\n", "\n").Split('\r', '\n').SelectMany(line => WrapLabel(line, available, available, Measure)).ToArray();
        double lineHeight = fontSize * LabelLineHeight;
        double keySize = layout.ShowDataLabelLegendKeys ? SeriesKeySize * fontSize : 0D;
        double keyWidth = layout.ShowDataLabelLegendKeys ? BubbleLabelKeyLead + keySize + BubbleLabelKeyGap : 0D;
        double width = keyWidth + lines.Max(Measure) + 2D * BubbleLabelSideInset;
        double height = lines.Length * lineHeight + 2D * BubbleLabelTopInset;
        if (width > drawing.Width || height > drawing.Height) {
            ReportRenderApproximation(snapshot.Name, "Data labels that do not fit the chart are left out.");
            return;
        }

        double left = layout.DataLabelPosition switch {
            OfficeChartDataLabelPosition.Left => center.X - radius - BubbleLabelDistance - width,
            OfficeChartDataLabelPosition.Center or OfficeChartDataLabelPosition.Top or OfficeChartDataLabelPosition.Bottom => center.X - width / 2D,
            _ => center.X + radius + BubbleLabelDistance
        };
        double top = layout.DataLabelPosition switch {
            OfficeChartDataLabelPosition.Top => center.Y - radius - BubbleLabelDistance - height,
            OfficeChartDataLabelPosition.Bottom => center.Y + radius + BubbleLabelDistance,
            _ => center.Y - height / 2D
        };
        if (settings != null) {
            left += settings.MovedRight * drawing.Width;
            top += settings.MovedDown * drawing.Height;
        }
        left = FitDataLabelX(drawing, left, width);
        top = FitDataLabelY(drawing, top, height);
        if (layout.PreventLabelOverlap) top = AvoidDataLabelCollision(drawing, left, top, width, height);
        AddDataLabelBox(drawing, style, left, top, width, height);
        if (keyWidth > 0D)
            AddBubbleKey(drawing, left + BubbleLabelSideInset + BubbleLabelKeyLead, top + height / 2D, keySize, pointColor, GetPointStyle(series, pointIndex));
        // A line stays beside its key even where the drawn font is narrower than the measured one.
        OfficeAlignment alignment = keyWidth > 0D && lines.Length == 1 ? OfficeAlignment.Left : OfficeAlignment.Center;
        for (int index = 0; index < lines.Length; index++)
            AddChartText(drawing, lines[index], left + keyWidth + BubbleLabelSideInset, top + BubbleLabelTopInset + index * lineHeight,
                width - keyWidth - 2D * BubbleLabelSideInset, lineHeight, fontSize,
                GetDataLabelTextColor(style, style.TextColor), alignment, style, fontFamily, fontStyle);
    }

    // Office keys a bubble series by a small bubble.
    private static void AddBubbleKey(OfficeDrawing drawing, double left, double centerY, double size, OfficeColor color, OfficeChartPointStyle? style) =>
        AddStyledPointShape(drawing, OfficeShape.Ellipse(size, size), left, centerY - size / 2D, color, style, null, 0D);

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
