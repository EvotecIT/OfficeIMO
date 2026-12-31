namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private const double MinimumValueAxisLabelWidth = 34D;
    private const double MaximumValueAxisLabelWidth = 92D;
    private const double AxisLabelHorizontalPadding = 6D;
    private const int MaximumMeasuredCategoryLabelCharacters = 512;

    private static void AddCategoryGridLines(OfficeDrawing drawing, OfficeChartSnapshot snapshot,
        OfficeChartLayout layout, bool horizontal, double plotLeft, double plotTop,
        double plotWidth, double plotHeight, bool minor, OfficeColor color,
        double lineWidth, OfficeStrokeDashStyle dashStyle) {
        bool office = layout.PlotDetails?.OfficeAxisSteps == true;
        if (IsScatterChart(snapshot.ChartType)) {
            IReadOnlyList<double> xValues = GetScatterXValues(snapshot.Data.Categories);
            List<OfficeSeries> series = GetRenderableScatterSeries(snapshot).Select(item => item.Series).ToList();
            ValueRange range = ApplyValueAxisScale(GetScatterPointRanges(series, xValues).XRange, layout, horizontal: true);
            IReadOnlyList<double> majorTicks = GetValueAxisMajorTicks(range, GetValueAxisMajorUnit(layout, horizontal: true));
            IReadOnlyList<double> ticks = minor
                ? GetLogarithmicMinorTicks(layout, horizontal: true, range) ??
                    GetValueAxisMinorTicks(range, GetValueAxisMinorUnit(layout, horizontal: true), majorTicks, office)
                : majorTicks;
            AddVerticalValueGridLines(drawing, plotLeft, plotTop, plotWidth, plotHeight,
                range, ticks, color, lineWidth, dashStyle);
            return;
        }

        int count = snapshot.Data.Categories.Count;
        if (count == 0) return;
        if (GetDateTickFractions(snapshot, layout, horizontal ? plotHeight : plotWidth, horizontal, minor) is { } dateTicks) {
            foreach (double tick in dateTicks.Where(tick => tick > 1E-6 && tick < 1D - 1E-6))
                AddShape(drawing, horizontal ? OfficeShape.Line(0D, 0D, plotWidth, 0D) : OfficeShape.Line(0D, 0D, 0D, plotHeight),
                    horizontal ? plotLeft : plotLeft + plotWidth * tick, horizontal ? plotTop + plotHeight * tick : plotTop, null, color, lineWidth, dashStyle);
            return;
        }
        if (office) {
            // Office draws major lines at the tick marks, both ends of the axis included, and minor ones halfway between.
            int spans = UsesTickMarkCategoryPoints(snapshot, layout) ? count - 1 : count;
            for (int index = 0; index < (minor ? spans : spans + 1); index++) {
                double fraction = spans == 0 ? 0D : (index + (minor ? 0.5D : 0D)) / spans;
                AddShape(drawing, horizontal ? OfficeShape.Line(0D, 0D, plotWidth, 0D) : OfficeShape.Line(0D, 0D, 0D, plotHeight),
                    horizontal ? plotLeft : plotLeft + plotWidth * fraction, horizontal ? plotTop + plotHeight * fraction : plotTop,
                    null, color, lineWidth, dashStyle);
            }
            return;
        }
        bool pointsAtEdges = IsLineChart(snapshot.ChartType) || IsAreaChart(snapshot.ChartType) || UsesTickMarkCategoryPoints(snapshot, layout);
        int intervals = pointsAtEdges ? count - 1 : count;
        if (intervals <= 0) return;
        int first = minor ? (pointsAtEdges ? 0 : 1) : (pointsAtEdges ? 1 : 0);
        int exclusiveEnd = minor ? intervals : (pointsAtEdges ? intervals : count);
        for (int index = first; index < exclusiveEnd; index++) {
            double fraction = pointsAtEdges
                ? (index + (minor ? 0.5D : 0D)) / intervals
                : (index + (minor ? 0D : 0.5D)) / intervals;
            if (horizontal) {
                double y = plotTop + plotHeight * fraction;
                AddShape(drawing, OfficeShape.Line(0D, 0D, plotWidth, 0D),
                    plotLeft, y, null, color, lineWidth, dashStyle);
            } else {
                double x = plotLeft + plotWidth * fraction;
                AddShape(drawing, OfficeShape.Line(0D, 0D, 0D, plotHeight),
                    x, plotTop, null, color, lineWidth, dashStyle);
            }
        }
    }

    // The layout and style with the text of the value axis on the given side as their axis text.
    private static OfficeChartLayout WithValueAxisText(OfficeChartLayout layout, bool horizontal) =>
        layout.ValueAxisText is not { } text || text.Horizontal != horizontal ? layout : layout with {
            ValueAxisText = null, AxisLabelFontSize = text.FontSize, AxisTextFontFamily = text.FontFamily, AxisTextFontStyle = text.FontStyle
        };

    private static OfficeChartStyle WithValueAxisText(OfficeChartStyle style, OfficeChartLayout layout, bool horizontal) =>
        layout.ValueAxisText is not { } text || text.Horizontal != horizontal ? style : style with { MutedTextColor = text.Color };

    private static double GetVerticalAxisLabelBandWidth(
        OfficeChartSnapshot snapshot,
        ValueRange valueRange,
        IReadOnlyList<double> valueTicks,
        OfficeChartLayout layout,
        bool percentDefault,
        bool horizontalValueAxis,
        double chartWidth,
        double minimumWidth = MinimumValueAxisLabelWidth) {
        if (horizontalValueAxis) {
            // The names beside a funnel may take a share of its width.
            if (layout.PlotDetails?.FitsLabelsInBars == true)
                return Math.Max(minimumWidth, Math.Min(chartWidth * FunnelNameShare, MeasureWidestCategory(snapshot.Data.Categories, layout)) + AxisLabelHorizontalPadding);
            return Math.Max(MeasureCategoryAxisLabelBandWidth(snapshot.Data.Categories, layout, minimumWidth),
                GetCategoryLevels(snapshot, layout) is { Joined: true } levels
                    ? MeasureCategoryAxisLabelBandWidth(levels.Outer.SelectMany(level => level.Select(group => group.Name)).ToArray(), layout, minimumWidth) : 0D);
        }

        return MeasureValueAxisLabelBandWidth(valueRange, valueTicks, layout, percentDefault, horizontalValueAxis: false, minimumWidth);
    }

    private static double GetHorizontalValueAxisLabelWidth(
        ValueRange valueRange,
        IReadOnlyList<double> valueTicks,
        OfficeChartLayout layout,
        bool percentDefault,
        double minimumWidth = MinimumValueAxisLabelWidth) =>
        MeasureValueAxisLabelBandWidth(valueRange, valueTicks, layout, percentDefault, horizontalValueAxis: true, minimumWidth);

    private static double MeasureValueAxisLabelBandWidth(
        ValueRange valueRange,
        IReadOnlyList<double> valueTicks,
        OfficeChartLayout layout,
        bool percentDefault,
        bool horizontalValueAxis,
        double minimumWidth = MinimumValueAxisLabelWidth) {
        layout = WithValueAxisText(layout, horizontalValueAxis);
        string? numberFormat = horizontalValueAxis ? layout.HorizontalAxisNumberFormat : layout.VerticalAxisNumberFormat;
        double? displayUnitDivisor = horizontalValueAxis ? layout.HorizontalAxisDisplayUnitDivisor : layout.VerticalAxisDisplayUnitDivisor;
        double widest = 0D;
        for (int i = 0; i < valueTicks.Count; i++) {
            string label = FormatAxisLabel(GetAxisSourceValue(valueTicks[i], layout, horizontalValueAxis), layout, percentDefault, numberFormat, displayUnitDivisor);
            widest = Math.Max(widest, MeasureAxisLabelWidth(label, layout));
        }

        if (valueTicks.Count == 0) {
            widest = Math.Max(
                MeasureAxisLabelWidth(FormatAxisLabel(GetAxisSourceValue(valueRange.Min, layout, horizontalValueAxis), layout, percentDefault, numberFormat, displayUnitDivisor), layout),
                MeasureAxisLabelWidth(FormatAxisLabel(GetAxisSourceValue(valueRange.Max, layout, horizontalValueAxis), layout, percentDefault, numberFormat, displayUnitDivisor), layout));
        }

        return ClampAxisLabelWidth(widest + AxisLabelHorizontalPadding, minimumWidth);
    }

    private static double MeasureCategoryAxisLabelBandWidth(IReadOnlyList<string> categories, OfficeChartLayout layout, double minimumWidth = MinimumValueAxisLabelWidth) =>
        ClampAxisLabelWidth(MeasureWidestCategory(categories, layout) + AxisLabelHorizontalPadding, minimumWidth);

    private static double MeasureWidestCategory(IReadOnlyList<string> categories, OfficeChartLayout layout) {
        double widest = 0D;
        int stride = GetCategoryLabelStride(categories.Count, horizontalBars: true, layout);
        for (int i = 0; i < categories.Count; i += stride) {
            string label = FormatCategoryAxisLabel(categories[i] ?? string.Empty, layout, i);
            if (!string.IsNullOrWhiteSpace(label)) {
                if (label.Length > MaximumMeasuredCategoryLabelCharacters) {
                    label = label.Substring(0, MaximumMeasuredCategoryLabelCharacters);
                }

                widest = Math.Max(widest, MeasureAxisLabelWidth(label, layout));
            }
        }

        return widest;
    }

    private static double MeasureAxisLabelWidth(string? label, OfficeChartLayout layout) {
        if (string.IsNullOrEmpty(label)) {
            return 0D;
        }

        var fontInfo = new OfficeFontInfo(
            string.IsNullOrWhiteSpace(layout.AxisTextFontFamily) ? OfficeFontInfo.Default.FamilyName : layout.AxisTextFontFamily!,
            layout.AxisLabelFontSize.ToPoints(),
            layout.AxisTextFontStyle ?? OfficeFontStyle.Regular);
        OfficeTextMeasurer measurer = OfficeTextMeasurer.Create(fontInfo);
        double measuredPixels = measurer.MeasureWidth(label, measurer.CreateStyle(fontInfo));
        return measuredPixels * OfficeTextMeasurer.PointsPerInch / OfficeTextMeasurer.DefaultDpi;
    }

    private static double ClampAxisLabelWidth(double width, double minimumWidth = MinimumValueAxisLabelWidth) =>
        Math.Min(MaximumValueAxisLabelWidth, Math.Max(minimumWidth, width));
}
