namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // Office divides an automatic value axis into at most this many intervals.
    private const int MaximumOfficeAxisIntervals = 10;

    // Office exports draw ten intervals of 12.4 points with 10-point labels, and fewer where those would be 11.4 points.
    private const double AxisIntervalFontHeights = 1.2D;

    // The horizontal axis of a bubble chart gets intervals of at least 46 points with 10-point labels, and may get eleven.
    // Office leaves about 42 points beside its plot.
    private const double BubbleIntervalFontHeights = 4.6D;
    private const double BubblePlotSideMargins = 42D;
    private const int MaximumBubbleAxisIntervals = 11;

    private static readonly double[] OfficeStepMantissas = { 1D, 2D, 5D };

    /// <summary>Limits the automatic value-axis intervals of a chart read from a file to what fits its plot.</summary>
    private static OfficeChartLayout WithOfficeAxisSteps(OfficeChartSnapshot snapshot, OfficeChartLayout layout, double width, double height,
        double contentTop, double topLegendHeight, double bottomLegendHeight, double legendWidth, bool percentDefaults) {
        if (layout.PlotDetails is not { OfficeAxisSteps: true } details) return layout;
        double plotWidth = Math.Max(1D, width - legendWidth - 20D - Math.Max(MinimumValueAxisLabelWidth + GetVerticalLevelBand(snapshot, layout),
                GetDataTableNameWidth(snapshot, layout)) - (HasVerticalAxisTitle(snapshot.ChartType, layout) ? GetAxisTitleBandHeight(layout, GetVerticalAxisTitle(snapshot.ChartType, layout)) : 0D));
        // The margins above and below the plot, as RenderCore sets them.
        double margins = 18D + (bottomLegendHeight > 0D ? 28D : 40D);
        double plotHeight = Math.Max(1D, height - contentTop - topLegendHeight - bottomLegendHeight - margins -
            (HasHorizontalAxisTitle(snapshot.ChartType, layout) ? GetAxisTitleBandHeight(layout, GetHorizontalAxisTitle(snapshot.ChartType, layout)) : 0D) - GetExtraCategoryBand(snapshot, layout, plotWidth));
        if (layout.ShowCategoryAxis && !IsBarChart(snapshot.ChartType) && CreateUnitBlock(layout.HorizontalUnit, false, width, height) is { } unit)
            plotHeight = Math.Max(1D, plotHeight - unit.Height - UnitLabelGap);
        double bubblePlotWidth = Math.Max(1D, width - legendWidth - BubblePlotSideMargins -
            (HasVerticalAxisTitle(snapshot.ChartType, layout) ? GetAxisTitleBandHeight(layout, GetVerticalAxisTitle(snapshot.ChartType, layout)) : 0D));
        if (layout.PlotAreaLayout is OfficeChartManualLayout placed) {
            bubblePlotWidth = Math.Max(1D, placed.Resolve(horizontal: true, width, 0D, plotWidth).Item2);
            plotWidth = Math.Max(1D, placed.Resolve(horizontal: true, width, 0D, plotWidth).Item2);
            plotHeight = Math.Max(1D, placed.Resolve(horizontal: false, height, 0D, plotHeight).Item2);
        }
        double horizontalSize = WithValueAxisText(layout, horizontal: true).AxisLabelFontSize.ToPoints(), verticalSize = WithValueAxisText(layout, horizontal: false).AxisLabelFontSize.ToPoints();
        details = WithOfficeBubbles(details, snapshot, width - legendWidth, height - contentTop - topLegendHeight - bottomLegendHeight -
            (contentTop > 0D ? OfficeTitleExtraHeight : 0D) - (topLegendHeight + bottomLegendHeight > 0D ? OfficeLegendExtraHeight : 0D));
        layout = layout with {
            PlotDetails = details with {
                MaximumHorizontalIntervals = details.BubbleAxisMargin.HasValue
                    ? FitIntervals(bubblePlotWidth / (horizontalSize * BubbleIntervalFontHeights), MaximumBubbleAxisIntervals)
                    : FitIntervals(plotWidth / (horizontalSize * AxisIntervalFontHeights)),
                MaximumVerticalIntervals = FitIntervals(plotHeight / (verticalSize * AxisIntervalFontHeights))
            }
        };
        if (layout.SecondaryValueAxis?.Look is { } look && snapshot.Data.Series.Any(series => series.AxisGroup == OfficeChartAxisGroup.Secondary))
            layout = WithSecondaryAxisSteps(snapshot, layout, IsBarChart(snapshot.ChartType), plotWidth, plotHeight, look.FontSize);

        bool scatter = IsScatterChart(snapshot.ChartType);
        if (!scatter && !IsBarChart(snapshot.ChartType)) return layout;
        // Labels of a horizontal value axis also need room beside each other.
        for (int limit = layout.PlotDetails!.MaximumHorizontalIntervals!.Value; limit >= 2; limit--) {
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
        // Two horizontal value axes leave their labels as much room as the one of a bubble chart.
        if (barChart) layout = layout with { PlotDetails = layout.PlotDetails! with { MaximumHorizontalIntervals = FitIntervals(plotWidth / (WithValueAxisText(layout, horizontal: true).AxisLabelFontSize.ToPoints() * BubbleIntervalFontHeights)) } };
        // The series of a deleted axis follow the steps of the other one.
        if (GetOnlyValueAxis(layout) == OfficeChartAxisGroup.Primary) return layout;
        for (int limit = FitIntervals(barChart ? plotWidth / (fontSize * BubbleIntervalFontHeights) : plotHeight / (fontSize * AxisIntervalFontHeights)); limit >= 2; limit--) {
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
            FitIntervals(radius / (WithValueAxisText(layout, horizontal: false).AxisLabelFontSize.ToPoints() * AxisIntervalFontHeights)), range.IsFixed);
    }

    private static int FitIntervals(double count, int maximum = MaximumOfficeAxisIntervals) => (int)Math.Max(2D, Math.Min(maximum, Math.Floor(count)));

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
