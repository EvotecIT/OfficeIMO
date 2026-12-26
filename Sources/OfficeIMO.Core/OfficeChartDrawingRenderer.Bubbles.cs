namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private static void AddBubbleMarker(OfficeDrawing drawing, OfficeSeries series,
        int pointIndex, OfficePoint center, double maximumBubbleSize,
        double maximumDiameter, OfficeChartBubbleSizeMode sizeMode,
        OfficeColor color) {
        double diameter = GetBubbleDiameter(series, pointIndex, maximumBubbleSize, maximumDiameter, sizeMode);
        if (diameter <= 0D) {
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
        double maximumDiameter, OfficeChartBubbleSizeMode sizeMode) {
        if (series.BubbleSizes == null || pointIndex < 0 || pointIndex >= series.BubbleSizes.Count || maximumBubbleSize <= 0D) return 0D;
        double size = series.BubbleSizes[pointIndex];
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

    /// <summary>Draws the label of a bubble the way Office places it: to its right unless another side is stored.</summary>
    private static void AddBubbleDataLabel(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartLayout layout,
        OfficeChartStyle style, string category, OfficeSeries series, OfficePoint center, double radius, int seriesIndex, int pointIndex) {
        if (radius <= 0D || !ShouldShowDataLabel(layout, seriesIndex, pointIndex)) return;
        string text = FormatDataLabel(layout, category, series, series.Values[pointIndex], 0D, pointIndex: pointIndex);
        if (string.IsNullOrWhiteSpace(text)) return;
        double fontSize = layout.DataLabelFontSize.ToPoints();
        string fontFamily = string.IsNullOrWhiteSpace(layout.DataLabelFontFamily) ? style.FontFamily : layout.DataLabelFontFamily!;
        OfficeFontStyle fontStyle = layout.DataLabelFontStyle ?? OfficeFontStyle.Regular;
        double Measure(string line) => MeasureChartTextWidth(line, fontFamily, fontSize, fontStyle);
        // A small chart still gets room for a few characters.
        double available = Math.Max(4D * fontSize, drawing.Width * BubbleLabelWidthRatio - 2D * BubbleLabelSideInset);
        string[] lines = text.Replace("\r\n", "\n").Split('\r', '\n').SelectMany(line => WrapLabel(line, available, available, Measure)).ToArray();
        double lineHeight = fontSize * LabelLineHeight;
        double width = lines.Max(Measure) + 2D * BubbleLabelSideInset;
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
        left = FitDataLabelX(drawing, left, width);
        top = FitDataLabelY(drawing, top, height);
        if (layout.PreventLabelOverlap) top = AvoidDataLabelCollision(drawing, left, top, width, height);
        AddDataLabelBox(drawing, style, left, top, width, height);
        for (int index = 0; index < lines.Length; index++)
            AddChartText(drawing, lines[index], left, top + BubbleLabelTopInset + index * lineHeight, width, lineHeight, fontSize,
                GetDataLabelTextColor(style, style.TextColor), OfficeAlignment.Center, style, fontFamily, fontStyle);
    }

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
        GetMaximumBubbleSize(snapshot.Data.Series) > 0D
            ? GetMaximumBubbleDiameter(plotWidth, plotHeight,
                snapshot.BubbleScalePercent)
            : 0D;

    private static void GetBubblePlotPadding(
        OfficeChartSnapshot snapshot, double maximumBubbleDiameter,
        double plotWidth, double plotHeight,
        out double horizontalPadding, out double verticalPadding) {
        double requestedPadding = maximumBubbleDiameter > 0D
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
        System.Collections.Generic.IReadOnlyList<OfficeSeries> series) {
        double maximum = 0D;
        for (int seriesIndex = 0; seriesIndex < series.Count; seriesIndex++) {
            IReadOnlyList<double>? sizes = series[seriesIndex].BubbleSizes;
            if (sizes == null) continue;
            for (int pointIndex = 0; pointIndex < sizes.Count; pointIndex++) {
                maximum = Math.Max(maximum, sizes[pointIndex]);
            }
        }
        return maximum;
    }
}
