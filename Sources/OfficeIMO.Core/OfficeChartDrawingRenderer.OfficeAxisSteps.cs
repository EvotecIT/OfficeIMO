namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // Office divides an automatic value axis into at most this many intervals.
    private const int MaximumOfficeAxisIntervals = 10;

    // An interval takes this many font sizes of the plot of a chart, and the plot some more beside all intervals. Office exports
    // with labels of 10 to 20 points draw 10 vertical intervals on 128 points but not on 126, and 10 horizontal ones on 356 but not on 352.
    private const double VerticalIntervalSize = 1.08D;
    private const double VerticalIntervalRest = 2D;
    // The rings of a radar chart come closer when there are few: four on 32 points, but not seven on 75.
    private const double RadarIntervalSize = 1.6D;
    private const double RadarIntervalRest = -3.45D;
    private const double HorizontalIntervalSize = 3.4D;
    private const double HorizontalIntervalRest = 1.55D;
    // The horizontal axis of a bubble chart may get eleven intervals.
    private const int MaximumBubbleAxisIntervals = 11;

    // What Office leaves free around an automatic plot, without the labels and the title.
    private const double OfficePlotSideMargin = 15.8D;
    private const double OfficePlotRightMargin = 11D;
    private const double OfficePlotTopMargin = 11.1D;
    private const double OfficePlotTitleMargin = 14.3D;
    private const double OfficePlotBottomMargin = 25D;
    private const double OfficePlotLegendMargin = 31D;

    private static readonly double[] OfficeStepMantissas = { 1D, 2D, 5D };

    /// <summary>Limits the automatic value-axis intervals of a chart read from a file to what fits its plot.</summary>
    private static OfficeChartLayout WithOfficeAxisSteps(OfficeChartSnapshot snapshot, OfficeChartLayout layout, double width, double height,
        double contentTop, double topLegendHeight, double bottomLegendHeight, double legendWidth, bool percentDefaults) {
        if (layout.PlotDetails is not { OfficeAxisSteps: true } details) return layout;
        bool barChart = IsBarChart(snapshot.ChartType), scatter = IsScatterChart(snapshot.ChartType);
        double horizontalSize = WithValueAxisText(layout, horizontal: true).AxisLabelFontSize.ToPoints(), verticalSize = WithValueAxisText(layout, horizontal: false).AxisLabelFontSize.ToPoints();
        double titleBand = HasVerticalAxisTitle(snapshot.ChartType, layout) ? GetAxisTitleBandHeight(layout, GetVerticalAxisTitle(snapshot.ChartType, layout)) : 0D;
        double plotWidth = Math.Max(1D, width - legendWidth - titleBand - OfficePlotSideMargin - OfficePlotRightMargin - GetDataTableNameWidth(snapshot, layout));
        double plotHeight = Math.Max(1D, height - contentTop - topLegendHeight - bottomLegendHeight -
            (contentTop > 0D ? OfficePlotTitleMargin : OfficePlotTopMargin) - (bottomLegendHeight > 0D ? OfficePlotLegendMargin : OfficePlotBottomMargin) -
            (HasHorizontalAxisTitle(snapshot.ChartType, layout) ? GetAxisTitleBandHeight(layout, GetHorizontalAxisTitle(snapshot.ChartType, layout)) : 0D));
        if (layout.ShowCategoryAxis && !barChart && CreateUnitBlock(layout.HorizontalUnit, false, width, height) is { } unit)
            plotHeight = Math.Max(1D, plotHeight - unit.Height - UnitLabelGap);
        double verticalRest = VerticalIntervalRest;
        if (layout.PlotAreaLayout is OfficeChartManualLayout placed) {
            // An inner plot area is as large as it is stored, without room for anything else.
            if (placed.Target != OfficeChartLayoutTarget.Outer) verticalRest = 0D;
            plotWidth = Math.Max(1D, placed.Resolve(horizontal: true, width, 0D, plotWidth).Item2);
            plotHeight = Math.Max(1D, placed.Resolve(horizontal: false, height, 0D, plotHeight).Item2);
        }
        details = WithOfficeBubbles(details, snapshot, width - legendWidth, height - contentTop - topLegendHeight - bottomLegendHeight -
            (contentTop > 0D ? OfficeTitleExtraHeight : 0D) - (topLegendHeight + bottomLegendHeight > 0D ? OfficeLegendExtraHeight : 0D));
        layout = layout with { PlotDetails = details with { MaximumVerticalIntervals = FitIntervals(plotHeight, VerticalIntervalSize, verticalRest, verticalSize) } };
        if (layout.PlotAreaLayout == null && layout.PlotDetails!.DataTable == null)
            plotWidth = Math.Max(1D, plotWidth - GetVerticalLabelWidth(snapshot, layout, barChart, percentDefaults, width));
        layout = layout with { PlotDetails = layout.PlotDetails! with { MaximumHorizontalIntervals =
            FitHorizontalIntervals(plotWidth, horizontalSize, details.BubbleAxisMargin.HasValue ? MaximumBubbleAxisIntervals : MaximumOfficeAxisIntervals) } };
        if (layout.SecondaryValueAxis?.Look is { } look && snapshot.Data.Series.Any(series => series.AxisGroup == OfficeChartAxisGroup.Secondary))
            layout = WithSecondaryAxisSteps(snapshot, layout, barChart, plotWidth, plotHeight, look.FontSize);

        if (!scatter && !barChart) return layout;
        // Labels of a horizontal value axis also need room beside each other.
        for (int limit = layout.PlotDetails!.MaximumHorizontalIntervals!.Value; limit >= 1; limit--) {
            layout = layout with { PlotDetails = layout.PlotDetails! with { MaximumHorizontalIntervals = limit } };
            ValueRange range = scatter
                ? ApplyValueAxisScale(GetScatterPointRanges(GetRenderableScatterSeries(snapshot).Select(item => item.Series).ToList(),
                    GetScatterXValues(snapshot.Data.Categories)).XRange, layout, horizontal: true)
                : GetPrimaryValueAxisRange(snapshot, layout, barChart: true, snapshot.Data.Series.Any(series => series.AxisGroup == OfficeChartAxisGroup.Secondary));
            IReadOnlyList<double> ticks = GetValueAxisMajorTicks(range, layout.HorizontalAxisMajorUnit);
            if ((ticks.Count - 1) * GetHorizontalValueAxisLabelWidth(range, ticks, layout, percentDefaults && !scatter, minimumWidth: 0D) <= plotWidth) break;
        }
        return layout;
    }

    private static OfficeChartLayout WithSecondaryAxisSteps(OfficeChartSnapshot snapshot, OfficeChartLayout layout, bool barChart, double plotWidth, double plotHeight, double fontSize) {
        // The series of a deleted axis follow the steps of the other one.
        if (GetOnlyValueAxis(layout) == OfficeChartAxisGroup.Primary) return layout;
        for (int limit = barChart ? FitHorizontalIntervals(plotWidth, fontSize) : FitVerticalIntervals(plotHeight, fontSize); limit >= 1; limit--) {
            layout = layout with { PlotDetails = layout.PlotDetails! with { MaximumSecondaryIntervals = limit } };
            if (!barChart) break;
            SecondaryAxisRenderContext axis = CreateSecondaryAxisRenderContext(snapshot, layout, barChart, showLabels: false);
            if ((axis.MajorTicks.Count - 1) * GetHorizontalValueAxisLabelWidth(axis.Range, axis.MajorTicks, axis.Layout, axis.UsesPercentDefaults, minimumWidth: 0D) <= plotWidth) break;
        }
        return layout;
    }

    // A radar axis has no headroom: a highest value of 9 ends the web at 9.
    private static ValueRange? GetOfficeRadarScale(ValueRange range, double radius, OfficeChartLayout layout) {
        if (!(range.Max > range.Min)) return null;
        double span = range.Max - range.Min;
        double low = !range.MayStartAtZero || range.Min <= 0D ? range.Min : span / range.Max > 1D / 6D ? 0D : range.Min - span / 2D;
        double high = !range.MayStartAtZero || range.Max >= 0D ? range.Max : span / -range.Min > 1D / 6D ? 0D : range.Max + span / 2D;
        return ResolveOfficeScale(low, high, low, high, automaticMin: true, automaticMax: true,
            FitIntervals(radius, RadarIntervalSize, RadarIntervalRest, WithValueAxisText(layout, horizontal: false).AxisLabelFontSize.ToPoints()), range.IsFixed);
    }

    // The room for the labels of the vertical axis, which stand on one side of an automatic plot.
    private static double GetVerticalLabelWidth(OfficeChartSnapshot snapshot, OfficeChartLayout layout, bool barChart, bool percentDefaults, double chartWidth) {
        if (!(barChart ? layout.ShowCategoryAxis && layout.ShowCategoryAxisLabels : layout.ShowValueAxis && layout.ShowValueAxisLabels)) return 0D;
        ValueRange range = GetPrimaryValueAxisRange(snapshot, layout, barChart, snapshot.Data.Series.Any(series => series.AxisGroup == OfficeChartAxisGroup.Secondary));
        return GetVerticalAxisLabelBandWidth(snapshot, range, GetValueAxisMajorTicks(range, GetValueAxisMajorUnit(layout, horizontal: barChart)),
            layout, percentDefaults, barChart, chartWidth, minimumWidth: 0D) - AxisLabelHorizontalPadding;
    }

    private static int FitVerticalIntervals(double height, double fontSize) => FitIntervals(height, VerticalIntervalSize, VerticalIntervalRest, fontSize);

    private static int FitHorizontalIntervals(double width, double fontSize, int maximum = MaximumOfficeAxisIntervals) =>
        FitIntervals(width, HorizontalIntervalSize, HorizontalIntervalRest, fontSize, maximum);

    private static int FitIntervals(double length, double interval, double rest, double fontSize, int maximum = MaximumOfficeAxisIntervals) =>
        (int)Math.Max(1D, Math.Min(maximum, Math.Floor((length / fontSize - rest) / interval + 1E-6)));

    // The smallest step of 1, 2 or 5 times a power of ten that needs no more than the given number of intervals.
    private static ValueRange? ResolveOfficeScale(double min, double max, double paddedMin, double paddedMax,
        bool automaticMin, bool automaticMax, int maximumIntervals, bool isFixed) {
        int firstExponent = (int)Math.Floor(Math.Log10((paddedMax - paddedMin) / maximumIntervals)) - 1;
        for (int exponent = firstExponent; exponent <= firstExponent + 3; exponent++) {
            double magnitude = Math.Pow(10D, exponent);
            foreach (double mantissa in OfficeStepMantissas) {
                double step = mantissa * magnitude;
                if (!(step > 0D) || double.IsInfinity(step)) continue;
                (double lower, double upper) = GetSteppedBounds(min, max, paddedMin, paddedMax, automaticMin, automaticMax, step, office: true);
                if (upper > lower && Math.Ceiling((upper - lower) / step - 1E-6) <= maximumIntervals)
                    return new ValueRange(lower, upper, step, isFixed, isResolved: true);
            }
        }
        return null;
    }
}
