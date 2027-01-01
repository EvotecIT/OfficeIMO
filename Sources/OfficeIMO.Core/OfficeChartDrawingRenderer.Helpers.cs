using System.Globalization;

namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private static bool IsBarChart(OfficeChartType kind) =>
        kind == OfficeChartType.BarClustered
        || kind == OfficeChartType.BarStacked
        || kind == OfficeChartType.BarStacked100;

    private static bool IsColumnChart(OfficeChartType kind) =>
        kind == OfficeChartType.ColumnClustered
        || kind == OfficeChartType.ColumnStacked
        || kind == OfficeChartType.ColumnStacked100;

    private static bool IsBarOrColumnChart(OfficeChartType kind) =>
        IsBarChart(kind) || IsColumnChart(kind);

    private static bool IsLineChart(OfficeChartType kind) =>
        kind == OfficeChartType.Line
        || kind == OfficeChartType.LineStacked
        || kind == OfficeChartType.LineStacked100;

    private static bool IsStackedLineChart(OfficeChartType kind) => kind == OfficeChartType.LineStacked;

    private static bool IsPercentStackedLineChart(OfficeChartType kind) => kind == OfficeChartType.LineStacked100;

    private static bool IsAreaChart(OfficeChartType kind) =>
        kind == OfficeChartType.Area
        || kind == OfficeChartType.AreaStacked
        || kind == OfficeChartType.AreaStacked100;

    private static bool IsScatterChart(OfficeChartType kind) =>
        kind == OfficeChartType.Scatter || kind == OfficeChartType.Bubble;

    private static bool IsRadarChart(OfficeChartType kind) => kind == OfficeChartType.Radar;

    private static bool IsStackedAreaChart(OfficeChartType kind) => kind == OfficeChartType.AreaStacked;

    private static bool IsPercentStackedAreaChart(OfficeChartType kind) => kind == OfficeChartType.AreaStacked100;

    private static bool IsStackedBarOrColumnChart(OfficeChartType kind) =>
        kind == OfficeChartType.ColumnStacked
        || kind == OfficeChartType.BarStacked;

    private static bool IsPercentStackedBarOrColumnChart(OfficeChartType kind) =>
        kind == OfficeChartType.ColumnStacked100
        || kind == OfficeChartType.BarStacked100;

    private static bool IsPieChart(OfficeChartType kind) => kind == OfficeChartType.Pie;

    private static bool IsDoughnutChart(OfficeChartType kind) => kind == OfficeChartType.Doughnut;

    private static OfficeChartType GetEffectiveSeriesKind(OfficeChartSnapshot snapshot, OfficeSeries series) =>
        series.ChartType ?? snapshot.ChartType;

    private static bool HasMixedCartesianSeriesKinds(OfficeChartSnapshot snapshot) {
        OfficeChartType? first = null;
        foreach (OfficeSeries series in snapshot.Data.Series) {
            OfficeChartType kind = GetEffectiveSeriesKind(snapshot, series);
            if (IsPieChart(kind) || IsDoughnutChart(kind) || IsRadarChart(kind)) {
                continue;
            }

            if (!first.HasValue) {
                first = kind;
                continue;
            }

            if (first.Value != kind) {
                return true;
            }
        }

        return false;
    }

    private static bool ShouldRenderSeriesAsBarOrColumn(OfficeChartSnapshot snapshot, OfficeSeries series) =>
        !HasMixedCartesianSeriesKinds(snapshot) || IsBarOrColumnChart(GetEffectiveSeriesKind(snapshot, series));

    private static bool ShouldRenderSeriesAsArea(OfficeChartSnapshot snapshot, OfficeSeries series) =>
        !HasMixedCartesianSeriesKinds(snapshot) || IsAreaChart(GetEffectiveSeriesKind(snapshot, series));

    private static bool ShouldRenderSeriesAsLine(OfficeChartSnapshot snapshot, OfficeSeries series) =>
        !HasMixedCartesianSeriesKinds(snapshot) || IsLineChart(GetEffectiveSeriesKind(snapshot, series));

    private static bool ShouldRenderSeriesAsScatter(OfficeChartSnapshot snapshot, OfficeSeries series) =>
        !HasMixedCartesianSeriesKinds(snapshot) || IsScatterChart(GetEffectiveSeriesKind(snapshot, series));

    private static double GetPositiveCategoryTotal(IReadOnlyList<OfficeSeries> series, int categoryIndex) {
        double total = 0D;
        for (int s = 0; s < series.Count; s++) {
            if (TryGetSeriesValue(series[s], categoryIndex, out double value)) {
                total += Math.Max(0D, value);
            }
        }

        return total;
    }

    // Percentage labels divide source values, so the total adds source values even when the series are
    // plotted on a logarithmic or reversed axis.
    private static double GetDataLabelCategoryTotal(IReadOnlyList<OfficeSeries> series, int categoryIndex) {
        double total = 0D;
        for (int s = 0; s < series.Count; s++) {
            if (TryGetSourceSeriesValue(series[s], categoryIndex, out double value) && value > 0D) total += value;
        }

        if (total > 0D) {
            return total;
        }

        for (int s = 0; s < series.Count; s++) {
            if (TryGetSourceSeriesValue(series[s], categoryIndex, out double value)) {
                total += Math.Abs(value);
            }
        }

        return total;
    }

    // A point's source value: the value itself, or what a logarithmic or reversed axis plotted it from.
    private static bool TryGetSourceSeriesValue(OfficeSeries series, int index, out double value) {
        if (!TryGetSeriesValue(series, index, out value)) return false;
        value = GetSourceSeriesValue(series, index, value);
        return IsFiniteChartValue(value);
    }

    private static double GetSourceSeriesValue(OfficeSeries series, int index, double plotted) =>
        series.SourcePointValues != null && index >= 0 && index < series.SourcePointValues.Count
            ? series.SourcePointValues[index]
            : series.SourceValue != null ? series.SourceValue(plotted) : plotted;

    private readonly struct PercentStackedTotals {
        internal PercentStackedTotals(double[] positive, double[] negative) {
            Positive = positive;
            Negative = negative;
        }

        internal double[] Positive { get; }
        internal double[] Negative { get; }
    }

    private static PercentStackedTotals BuildPercentStackedTotals(IReadOnlyList<OfficeSeries> series, int categoryCount) {
        var positive = new double[categoryCount];
        var negative = new double[categoryCount];
        for (int s = 0; s < series.Count; s++) {
            for (int categoryIndex = 0; categoryIndex < categoryCount; categoryIndex++) {
                if (!TryGetSeriesValue(series[s], categoryIndex, out double value)) {
                    continue;
                }

                if (value > 0D) {
                    positive[categoryIndex] += value;
                } else if (value < 0D) {
                    negative[categoryIndex] += Math.Abs(value);
                }
            }
        }

        return new PercentStackedTotals(positive, negative);
    }

    private static double NormalizePercentStackedValue(PercentStackedTotals totals, int categoryIndex, double value) {
        if (value == 0D) {
            return 0D;
        }

        double total = value > 0D ? totals.Positive[categoryIndex] : totals.Negative[categoryIndex];
        return total <= 0D ? 0D : value / total;
    }

    private static ValueRange GetPercentStackedSeriesRange(IReadOnlyList<OfficeSeries> series, int categoryCount) {
        // A stack spans only the side its values lie on, so an all-negative stack (including a positive
        // stack plotted on a reversed axis) fills -100% to 0.
        PercentStackedTotals totals = BuildPercentStackedTotals(series, categoryCount);
        bool positive = false, negative = false;
        for (int category = 0; category < categoryCount; category++) {
            positive |= totals.Positive[category] > 0D;
            negative |= totals.Negative[category] > 0D;
        }

        return (negative ? new ValueRange(-1D, positive ? 1D : 0D) : new ValueRange(0D, 1D)).AsFixed();
    }

    // The range of values that are drawn from zero. Office leaves zero out of an automatic axis when the values of a
    // chart lie close together, which only the values themselves can tell.
    private static ValueRange GetBaselineRange(ValueRange range, bool office) =>
        office && !range.SingleValue.HasValue
            ? new ValueRange(range.Min, range.Max) { MayStartAtZero = true }
            : ExpandFlatRange(Math.Min(0D, range.SingleValue ?? range.Min), Math.Max(0D, range.SingleValue ?? range.Max));

    private static ValueRange GetStackedSeriesRange(IReadOnlyList<OfficeSeries> series, int categoryCount, bool office) {
        double min = office ? double.PositiveInfinity : 0D;
        double max = office ? double.NegativeInfinity : 0D;
        for (int category = 0; category < categoryCount; category++) {
            double positive = 0D;
            double negative = 0D;
            for (int s = 0; s < series.Count; s++) {
                if (!TryGetSeriesValue(series[s], category, out double value)) {
                    continue;
                }

                if (series[s].StackBases is { } bases) {
                    if (bases[category] + value >= 0D) positive = Math.Max(positive, bases[category] + value);
                    else negative = Math.Min(negative, bases[category] + value);
                } else if (value >= 0D) {
                    positive += value;
                } else {
                    negative += value;
                }

                if (office) {
                    double total = series[s].StackBases is { } starts ? starts[category] + value : value >= 0D ? positive : negative;
                    min = Math.Min(min, total);
                    max = Math.Max(max, total);
                }
            }

            if (office) continue;
            if (positive > max) {
                max = positive;
            }

            if (negative < min) {
                min = negative;
            }
        }

        return min > max ? ExpandFlatRange(0D, 0D) : office ? GetBaselineRange(ExpandFlatRange(min, max), office) : ExpandFlatRange(min, max);
    }

    private static bool TryGetSeriesValue(OfficeSeries series, int index, out double value) {
        value = 0D;
        if (index < 0 || index >= series.Values.Count) {
            return false;
        }

        value = series.Values[index];
        return IsFiniteChartValue(value);
    }

    private static double GetSeriesValue(OfficeSeries series, int index) {
        return TryGetSeriesValue(series, index, out double value) ? value : 0D;
    }

    private static bool IsFiniteChartValue(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    private static double ToPlotY(double value, double min, double max, double plotTop, double plotHeight) {
        double ratio = GetPlotRatio(value, min, max);
        return plotTop + plotHeight - plotHeight * ratio;
    }

    private static double ToPlotX(double value, double min, double max, double plotLeft, double plotWidth) {
        double ratio = GetPlotRatio(value, min, max);
        return plotLeft + plotWidth * ratio;
    }

    private static double GetPlotRatio(double value, double min, double max) {
        double ratio = GetUnclampedPlotRatio(value, min, max);
        if (ratio < 0D) {
            ratio = 0D;
        } else if (ratio > 1D) {
            ratio = 1D;
        }
        return ratio;
    }

    private static double GetUnclampedPlotRatio(double value, double min, double max) {
        double range = max - min;
        return range <= 0D ? 0.5D : double.IsInfinity(range)
            ? (value * 0.5D - min * 0.5D) / (max * 0.5D - min * 0.5D)
            : (value - min) / range;
    }

    private static IReadOnlyList<double> GetScatterXValues(IReadOnlyList<string> categories) {
        var values = new double[categories.Count];
        for (int i = 0; i < categories.Count; i++) {
            if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(categories[i], NumberStyles.Float, CultureInfo.InvariantCulture, out double value) &&
                !double.IsNaN(value) &&
                !double.IsInfinity(value)) {
                values[i] = value;
            } else {
                values[i] = i + 1D;
            }
        }

        return values;
    }

    private static ValueRange GetScatterXRange(IReadOnlyList<OfficeSeries> series, IReadOnlyList<double> sharedXValues) {
        var values = new List<double>(sharedXValues.Count);
        bool hasSeriesXValues = false;
        bool usesSharedXValues = false;
        for (int s = 0; s < series.Count; s++) {
            IReadOnlyList<double>? xValues = series[s].XValues;
            if (xValues == null) {
                usesSharedXValues = true;
                continue;
            }

            hasSeriesXValues = true;
            values.AddRange(xValues);
        }

        if (hasSeriesXValues && usesSharedXValues) {
            values.AddRange(sharedXValues);
        }

        return hasSeriesXValues ? GetFiniteRange(values) : GetFiniteRange(sharedXValues);
    }

    private static (ValueRange XRange, ValueRange YRange) GetScatterPointRanges(IReadOnlyList<OfficeSeries> series, IReadOnlyList<double> sharedXValues) {
        var xValues = new List<double>();
        var yValues = new List<double>();
        for (int s = 0; s < series.Count; s++) {
            IReadOnlyList<double> seriesXValues = series[s].XValues ?? sharedXValues;
            int pointCount = Math.Min(seriesXValues.Count, series[s].Values.Count);
            for (int i = 0; i < pointCount; i++) {
                if (!TryGetSeriesValue(series[s], i, out double yValue)) {
                    continue;
                }

                double xValue = seriesXValues[i];
                if (!IsFiniteChartValue(xValue)) {
                    continue;
                }

                xValues.Add(xValue);
                yValues.Add(yValue);
                AddErrorBarExtents(series[s], seriesXValues, i, xValue, xBars: true, xValues);
                AddErrorBarExtents(series[s], series[s].Values, i, yValue, xBars: false, yValues);
            }
            // Office widens the x axis to show a trendline's forecasts.
            xValues.AddRange(GetForecastXExtents(series[s], seriesXValues));
        }

        return xValues.Count == 0 || yValues.Count == 0
            ? (GetScatterXRange(series, sharedXValues), GetFiniteSeriesRange(series))
            : (GetFiniteRange(xValues), GetFiniteRange(yValues));
    }

    private static IReadOnlyList<OfficePoint> CreateRadarPoints(int count, double centerX, double centerY, double radius) {
        var points = new List<OfficePoint>(count);
        for (int i = 0; i < count; i++) {
            points.Add(CreateRadarPoint(i, count, centerX, centerY, radius));
        }

        return points;
    }

    private static OfficePoint CreateRadarPoint(int index, int count, double centerX, double centerY, double radius) {
        double angle = -Math.PI / 2D + Math.PI * 2D * index / count;
        return new OfficePoint(centerX + Math.Cos(angle) * radius, centerY + Math.Sin(angle) * radius);
    }

    /// <summary>
    /// The plotted x values a scatter trendline's forecasts reach, for a trendline the renderer draws: forecasts extend
    /// from the same drawable samples as the drawn curve. Forecasts are in source units, so on a logarithmic or reversed
    /// axis they are measured there and plotted back; a forecast end the axis cannot draw is left out.
    /// </summary>
    private static IEnumerable<double> GetForecastXExtents(OfficeSeries series, IReadOnlyList<double> seriesX) {
        if (series.Trendline is not OfficeChartTrendline trendline || trendline.Type == OfficeChartTrendlineType.MovingAverage ||
            trendline.Forward <= 0D && trendline.Backward <= 0D) yield break;
        Func<double, double>? toPlot = series.SourceXValue != null ? series.PlotXValue : null;
        GetTrendlineSamples(series, seriesX, out List<double> xs, out List<double> ys);
        Func<double, double>? plotValue = series.SourceValue != null ? series.PlotValue : null;
        if (!TryFitDrawableTrendline(trendline, xs, ys, toPlot, plotValue, out _, out _, out _, out double[] drawable)) yield break;
        double first = drawable.Min() - trendline.Backward;
        double last = drawable.Max() + trendline.Forward;
        if (toPlot != null) {
            first = toPlot(first);
            last = toPlot(last);
        }
        if (IsFiniteChartValue(first)) yield return first;
        if (IsFiniteChartValue(last)) yield return last;
    }

    // Office's automatic value axis scale also covers the reach of the series' error bars.
    private static void AddErrorBarExtents(OfficeSeries series, IReadOnlyList<double> values, int index, double value, bool xBars,
        List<double> extents) {
        if (series.ErrorBars == null) return;
        foreach (OfficeChartErrorBars bars in series.ErrorBars) {
            if (bars.AlongCategoryAxis != xBars ||
                !TryGetPlottedErrorSpan(series, bars, index, value, 0D, xBars, values, out _, out double minusEnd, out double plusEnd)) continue;
            // An end past a logarithmic axis edge does not stretch the axis.
            if (IsFiniteChartValue(minusEnd)) extents.Add(minusEnd);
            if (IsFiniteChartValue(plusEnd)) extents.Add(plusEnd);
        }
    }

    /// <summary>The plotted reach of a series' error bars along one axis, for the points it plots.</summary>
    private static IEnumerable<double> GetErrorBarExtents(OfficeSeries series, bool xBars) {
        if (series.ErrorBars == null) return Array.Empty<double>();
        IReadOnlyList<double>? values = xBars ? series.XValues : series.Values;
        if (values == null) return Array.Empty<double>();
        var extents = new List<double>();
        for (int index = 0; index < values.Count && index < series.Values.Count; index++) {
            if (!IsFiniteChartValue(values[index]) || !TryGetSeriesValue(series, index, out _)) continue;
            AddErrorBarExtents(series, values, index, values[index], xBars, extents);
        }
        return extents;
    }

    private static ValueRange GetFiniteSeriesRange(IReadOnlyList<OfficeSeries> series) {
        bool any = false;
        double min = 0D;
        double max = 0D;
        foreach (OfficeSeries item in series) {
            IReadOnlyList<double> extents = item.Boxes == null ? item.Values : item.Boxes.Where(box => box != null).SelectMany(box => box!.Extents).ToList();
            if (item.ErrorBars != null) {
                var withBars = new List<double>(item.Values);
                for (int index = 0; index < item.Values.Count; index++)
                    if (IsFiniteChartValue(item.Values[index]))
                        AddErrorBarExtents(item, item.Values, index, item.Values[index], xBars: false, withBars);
                extents = withBars;
            }
            foreach (double value in extents) {
                if (double.IsNaN(value) || double.IsInfinity(value)) {
                    continue;
                }

                if (!any) {
                    min = value;
                    max = value;
                    any = true;
                } else {
                    if (value < min) {
                        min = value;
                    }

                    if (value > max) {
                        max = value;
                    }
                }
            }
        }

        return any ? ExpandFlatRange(min, max) : new ValueRange(0D, 1D);
    }

    private const int MaximumPowerTicks = 512;

    private static ValueRange ApplyValueAxisScale(ValueRange range, OfficeChartLayout layout, bool horizontal) {
        if (range.IsResolved) return range;
        ValueRange scaled = ResolveValueAxisScale(range, layout, horizontal);
        if (layout.PlotDetails?.OfficeAxisSteps != true) return scaled;
        if (!GetLogBase(layout, horizontal).HasValue) {
            // Office counts the steps from a stored minimum, or else from a stored maximum.
            double? minimum = horizontal ? layout.HorizontalAxisMinimum : layout.VerticalAxisMinimum;
            double? maximum = horizontal ? layout.HorizontalAxisMaximum : layout.VerticalAxisMaximum;
            double? origin = IsReversedValueAxis(layout, horizontal) ? maximum ?? minimum : minimum ?? maximum;
            return origin.HasValue ? scaled with { TickOrigin = origin } : scaled;
        }
        // Office skips powers whose labels would come too close along the horizontal axis of a bubble chart.
        int limit = horizontal && layout.PlotDetails.BubbleAxisMargin.HasValue ? layout.PlotDetails.MaximumHorizontalIntervals ?? MaximumPowerTicks : MaximumPowerTicks;
        double powerStep = Math.Max(1D, Math.Ceiling((scaled.Max - scaled.Min) / limit));
        return scaled.WithPowerTicks(IsReversedValueAxis(layout, horizontal), powerStep);
    }

    private static ValueRange ResolveValueAxisScale(ValueRange range, OfficeChartLayout layout, bool horizontal) {
        bool explicitMin = horizontal ? layout.HorizontalAxisMinimum.HasValue : layout.VerticalAxisMinimum.HasValue;
        bool explicitMax = horizontal ? layout.HorizontalAxisMaximum.HasValue : layout.VerticalAxisMaximum.HasValue;
        double min = horizontal
            ? layout.HorizontalAxisMinimum ?? range.Min
            : layout.VerticalAxisMinimum ?? range.Min;
        double max = horizontal
            ? layout.HorizontalAxisMaximum ?? range.Max
            : layout.VerticalAxisMaximum ?? range.Max;
        // The axis of a single bubble is scaled from its value alone.
        bool singleBubble = layout.PlotDetails?.BubbleAxisMargin.HasValue == true && !explicitMin && !explicitMax && range.SingleValue is < 0D or > 0D;
        if (singleBubble) {
            min = max = range.SingleValue!.Value;
        } else if (max <= min) {
            double span = range.Max - range.Min;
            if (double.IsNaN(span) || double.IsInfinity(span) || span <= 0D)
                span = 1D;
            if (!explicitMin && !explicitMax) return new ValueRange(range.Min, range.Max, null, range.IsFixed, isResolved: true);
            if (explicitMin && !explicitMax) max = min + span;
            else if (explicitMax && !explicitMin) min = max - span;
            else throw new ArgumentException("The value-axis maximum must exceed its minimum.", nameof(layout));
            if (double.IsInfinity(min) || double.IsInfinity(max) || max <= min)
                throw new ArgumentException("The value-axis bounds cannot form a finite range.", nameof(layout));
            explicitMin = explicitMax = true;
        }

        double? explicitUnit = GetValueAxisMajorUnit(layout, horizontal);
        ValueRange marked = singleBubble ? new ValueRange(Math.Min(0D, min), Math.Max(0D, max)) : new ValueRange(min, max);
        if (explicitUnit.HasValue && (explicitUnit.Value <= 0D || ExceedsAxisUnitBudget(marked, explicitUnit, 32)))
            explicitUnit = null;
        return ResolveNiceScale(min, max, !explicitMin && !range.IsFixed, !explicitMax && !range.IsFixed, explicitUnit, range.IsFixed,
            horizontal ? layout.PlotDetails?.MaximumHorizontalIntervals : layout.PlotDetails?.MaximumVerticalIntervals,
            layout.PlotDetails?.BubbleAxisMargin, range.MayStartAtZero, layout.PlotDetails?.HeadroomFromSpan == true, layout.PlotDetails?.OfficeAxisSteps == true,
            // The highest value of a 3-D chart may touch the end of its axis.
            layout.PlotDetails?.ThreeD != null ? 0D : AutomaticAxisHeadroom);
    }

    // Automatic value-axis bounds follow the chart contract: round steps of 1, 2, 2.5 or 5
    // times a power of ten, four or five intervals where possible, and a maximum above the
    // data so the tallest mark never touches the top of the plot.
    private const double AutomaticAxisHeadroom = 0.05D;
    private static readonly double[] NiceStepMantissas = { 1D, 2D, 2.5D, 5D };

    private static ValueRange ResolveNiceScale(double min, double max, bool automaticMin, bool automaticMax,
        double? majorUnit, bool isFixed, int? maximumIntervals = null, double? bubbleMargin = null,
        bool mayStartAtZero = false, bool headroomFromSpan = false, bool office = false, double headroom = AutomaticAxisHeadroom) {
        double span = max - min;
        bool single = bubbleMargin.HasValue && span == 0D && min != 0D;
        if (!(span > 0D || single) || double.IsInfinity(span))
            return new ValueRange(min, max, majorUnit, isFixed, isResolved: true);
        double paddedMin = min;
        double paddedMax = max;
        if (automaticMin) {
            // Positive data starts at zero unless the values sit in a narrow band far from it.
            if (min > 0D && (single || span / max > 1D / 6D)) paddedMin = 0D;
            else if (min < 0D || min > 0D) paddedMin = min - span * headroom;
            // Bars, areas and lines keep half their spread below the lowest value.
            if (mayStartAtZero && min > 0D && paddedMin != 0D) paddedMin = min - span / 2D;
            if (min >= 0D && paddedMin < 0D) paddedMin = 0D;
        }
        if (automaticMax) {
            if (max < 0D && (single || span / -min > 1D / 6D)) paddedMax = 0D;
            else if (mayStartAtZero && max < 0D) paddedMax = max + span / 2D;
            else if (max > 0D || max < 0D) paddedMax = max + (mayStartAtZero && !headroomFromSpan && paddedMin == 0D ? max : span) * headroom;
            if (max <= 0D && paddedMax > 0D) paddedMax = 0D;
            if (mayStartAtZero && !headroomFromSpan && automaticMin && paddedMax == 0D && min < 0D) paddedMin = min + min * headroom;
        }
        if (bubbleMargin.HasValue) {
            // Bubbles need their radius on both sides, counted from zero where the axis starts there.
            bool fromZero = automaticMin && min > 0D && paddedMin == 0D, toZero = automaticMax && max < 0D && paddedMax == 0D;
            double margin = bubbleMargin.Value * (fromZero ? max : toZero ? -min : span);
            if (automaticMin) paddedMin = fromZero ? Math.Min(0D, min - margin) : min - margin;
            if (automaticMax) paddedMax = toZero ? Math.Max(0D, max + margin) : max + margin;
        }

        if (majorUnit.HasValue) {
            (double lower, double upper) = GetSteppedBounds(min, max, paddedMin, paddedMax, automaticMin, automaticMax, majorUnit.Value, office);
            return new ValueRange(lower, upper, majorUnit, isFixed, isResolved: true);
        }

        if (maximumIntervals.HasValue && ResolveOfficeScale(min, max, paddedMin, paddedMax, automaticMin, automaticMax,
                maximumIntervals.Value, isFixed) is ValueRange officeScale) return officeScale;

        double bestLower = paddedMin, bestUpper = paddedMax, bestStep = 0D;
        int bestTier = int.MaxValue;
        double bestSpan = double.MaxValue;
        int bestPenalty = int.MaxValue;
        int baseExponent = (int)Math.Floor(Math.Log10((paddedMax - paddedMin) / 5D));
        for (int exponent = baseExponent - 1; exponent <= baseExponent + 1; exponent++) {
            double magnitude = Math.Pow(10D, exponent);
            foreach (double mantissa in NiceStepMantissas) {
                double step = mantissa * magnitude;
                if (!(step > 0D) || double.IsInfinity(step)) continue;
                double lower = automaticMin ? FloorToStep(paddedMin, step) : min;
                double upper = automaticMax ? CeilingToStep(paddedMax, step) : max;
                int intervals = (int)Math.Round((upper - lower) / step);
                if (intervals < 1 || intervals > 12) continue;
                int tier = intervals is 4 or 5 ? 0 : intervals is 3 or 6 ? 1 : intervals is 2 or 7 or 8 ? 2 : 3;
                double candidateSpan = upper - lower;
                int penalty = (mantissa == 2.5D ? 2 : 0) + Math.Abs(5 - intervals);
                bool better = tier < bestTier ||
                    tier == bestTier && candidateSpan < bestSpan - Math.Abs(bestSpan) * 1E-9 ||
                    tier == bestTier && Math.Abs(candidateSpan - bestSpan) <= Math.Abs(bestSpan) * 1E-9 && penalty < bestPenalty;
                if (!better) continue;
                bestTier = tier;
                bestSpan = candidateSpan;
                bestPenalty = penalty;
                bestStep = step;
                bestLower = lower;
                bestUpper = upper;
            }
        }

        return bestStep > 0D
            ? new ValueRange(bestLower, bestUpper, bestStep, isFixed, isResolved: true)
            : new ValueRange(min, max, null, isFixed, isResolved: true);
    }

    // The ends of an axis with this step. Office counts the steps from an end that is stored.
    private static (double Lower, double Upper) GetSteppedBounds(double min, double max, double paddedMin, double paddedMax,
        bool automaticMin, bool automaticMax, double step, bool office) {
        if (office && automaticMin != automaticMax) {
            return automaticMax
                ? (min, CleanSteppedValue(min + Math.Ceiling((paddedMax - min) / step - 1E-9) * step, step))
                : (CleanSteppedValue(max - Math.Ceiling((max - paddedMin) / step - 1E-9) * step, step), max);
        }
        return (automaticMin ? FloorToStep(paddedMin, step) : min, automaticMax ? CeilingToStep(paddedMax, step) : max);
    }

    // Removes binary noise from a value counted from a stored end, which can have more decimals than the step.
    private static double CleanSteppedValue(double value, double step) {
        int decimals = Math.Max(0, 10 - (int)Math.Floor(Math.Log10(step)));
        return decimals > 15 ? value : OfficeRounding.Round(value, decimals, MidpointRounding.AwayFromZero);
    }

    private static double FloorToStep(double value, double step) => CleanStepMultiple(Math.Floor(value / step + 1E-9) * step, step);

    private static double CeilingToStep(double value, double step) => CleanStepMultiple(Math.Ceiling(value / step - 1E-9) * step, step);

    // Removes binary noise such as 0.30000000000000004 from step multiples.
    private static double CleanStepMultiple(double value, double step) {
        int decimals = Math.Max(0, Math.Min(15, 1 - (int)Math.Floor(Math.Log10(step))));
        return OfficeRounding.Round(value, decimals, MidpointRounding.AwayFromZero);
    }

    private static bool HasValueAxisScale(OfficeChartLayout layout, bool horizontal) =>
        horizontal
            ? layout.HorizontalAxisMinimum.HasValue || layout.HorizontalAxisMaximum.HasValue || layout.HorizontalAxisMajorUnit.HasValue || layout.HorizontalAxisMinorUnit.HasValue
            : layout.VerticalAxisMinimum.HasValue || layout.VerticalAxisMaximum.HasValue || layout.VerticalAxisMajorUnit.HasValue || layout.VerticalAxisMinorUnit.HasValue;

    private static double? GetValueAxisMajorUnit(OfficeChartLayout layout, bool horizontal) =>
        horizontal ? layout.HorizontalAxisMajorUnit : layout.VerticalAxisMajorUnit;

    private static double? GetValueAxisMinorUnit(OfficeChartLayout layout, bool horizontal) =>
        horizontal ? layout.HorizontalAxisMinorUnit : layout.VerticalAxisMinorUnit;

    internal static bool HasUnsupportedAxisUnitBudget(OfficeChartSnapshot snapshot) {
        snapshot = ApplyCalculation(ApplyWaterfall(snapshot));
        if (IsRadarChart(snapshot.ChartType))
            return snapshot.Layout.HorizontalAxisMajorUnit.HasValue || snapshot.Layout.HorizontalAxisMinorUnit.HasValue ||
                snapshot.Layout.VerticalAxisMajorUnit.HasValue || snapshot.Layout.VerticalAxisMinorUnit.HasValue;
        if (IsPieChart(snapshot.ChartType) || IsDoughnutChart(snapshot.ChartType) || IsHierarchyChart(snapshot.ChartType))
            return false;
        bool hasSecondary = snapshot.Data.Series.Any(series => series.AxisGroup == OfficeChartAxisGroup.Secondary);
        // Beside a deleted axis the ranges of both groups are put together as they are plotted.
        bool shared = hasSecondary && GetOnlyValueAxis(snapshot.Layout).HasValue;
        // Blanks drawn as zero widen that range too.
        if (shared) snapshot = ApplyValueAxisScales(ApplyBlankDisplay(snapshot));
        OfficeChartLayout layout = snapshot.Layout;
        bool barChart = IsBarChart(snapshot.ChartType);
        ValueRange primary = GetPrimaryValueAxisRange(snapshot, layout, barChart, hasSecondary);
        // The marks of a plotted logarithmic axis follow its powers, not its units.
        if (!(shared && primary.PowerTicks) && (ExceedsAxisUnitBudget(primary, GetValueAxisMajorUnit(layout, barChart), 32) ||
            ExceedsMinorAxisUnitBudget(primary, GetValueAxisMajorUnit(layout, barChart),
                GetValueAxisMinorUnit(layout, barChart), barChart
                    ? layout.HorizontalAxisMinorTickMark != OfficeChartAxisTickMark.None
                    : layout.VerticalAxisMinorTickMark != OfficeChartAxisTickMark.None))) return true;
        // Then both also have the same length and units.
        if (hasSecondary && !shared && layout.SecondaryValueAxis is OfficeChartValueAxisLayout secondary) {
            var secondaryLayout = new OfficeChartLayout() {
                HorizontalAxisMinimum = secondary.Minimum,
                HorizontalAxisMaximum = secondary.Maximum,
                VerticalAxisMinimum = secondary.Minimum,
                VerticalAxisMaximum = secondary.Maximum
            };
            ValueRange secondaryRange = ApplyValueAxisScale(
                GetAxisGroupValueRange(snapshot, layout, OfficeChartAxisGroup.Secondary, barChart),
                secondaryLayout, horizontal: barChart);
            if (ExceedsAxisUnitBudget(secondaryRange, secondary.MajorUnit, 32) ||
                ExceedsMinorAxisUnitBudget(secondaryRange, secondary.MajorUnit,
                    secondary.MinorUnit, (secondary.MinorTickMark ?? layout.VerticalAxisMinorTickMark) !=
                        OfficeChartAxisTickMark.None || (secondary.MinorTickMark ?? layout.HorizontalAxisMinorTickMark) !=
                        OfficeChartAxisTickMark.None)) return true;
        }
        if (!IsScatterChart(snapshot.ChartType)) return false;
        IReadOnlyList<double> sharedX = GetScatterXValues(snapshot.Data.Categories);
        List<OfficeSeries> series = GetRenderableScatterSeries(snapshot).Select(item => item.Series).ToList();
        ValueRange horizontal = ApplyValueAxisScale(GetScatterPointRanges(series, sharedX).XRange,
            layout, horizontal: true);
        return ExceedsAxisUnitBudget(horizontal, layout.HorizontalAxisMajorUnit, 32) ||
            ExceedsAxisUnitBudget(horizontal, layout.HorizontalAxisMinorUnit, 96);
    }

    private static bool ExceedsAxisUnitBudget(ValueRange range, double? unit, int maximumTicks) {
        if (!unit.HasValue || unit.Value <= 0D) return false;
        double intervals = (range.Max - range.Min) / unit.Value;
        return double.IsNaN(intervals) || double.IsInfinity(intervals) ||
            intervals < 1D || intervals >= maximumTicks;
    }

    private static bool ExceedsMinorAxisUnitBudget(ValueRange range, double? majorUnit,
        double? minorUnit, bool automaticWhenVisible) {
        if (!minorUnit.HasValue && automaticWhenVisible)
            minorUnit = (majorUnit ?? (range.Max - range.Min) / 4D) / 5D;
        return ExceedsAxisUnitBudget(range, minorUnit, 96);
    }

    private static IReadOnlyList<double> GetValueAxisMajorTicks(ValueRange range, double? majorUnit) {
        double span = range.Max - range.Min;
        if (span <= 0D) {
            return new[] { range.Min, range.Max };
        }

        if (range.PowerTicks && span >= 1D && span / range.PowerStep <= MaximumPowerTicks) {
            // A logarithmic axis is marked at each power counted from its minimum; a maximum between powers is only the plot edge.
            int powers = (int)Math.Floor(span / range.PowerStep + 1E-9D);
            return Enumerable.Range(0, powers + 1).Select(power => range.PowersFromMax ? range.Max - (powers - power) * range.PowerStep : range.Min + power * range.PowerStep)
                .Select(tick => Math.Abs(tick - Math.Round(tick)) < 1E-9D ? Math.Round(tick) : tick).ToArray();
        }

        if (!majorUnit.HasValue || majorUnit.Value <= 0D) {
            double? automaticUnit = range.AutoMajorUnit ??
                ResolveNiceScale(range.Min, range.Max, automaticMin: false, automaticMax: false, majorUnit: null, isFixed: true).AutoMajorUnit;
            if (!automaticUnit.HasValue || ExceedsAxisUnitBudget(range, automaticUnit, 32)) {
                return new[] { range.Min, range.Max };
            }

            // Automatic ticks sit on multiples of the unit; an authored bound between
            // multiples is the plot edge, not another label.
            if (range.TickOrigin.HasValue) return GetTicksFrom(range, automaticUnit.Value);
            var automaticTicks = new List<double>();
            double first = CeilingToStep(range.Min, automaticUnit.Value);
            double tolerance = automaticUnit.Value * 1E-6;
            for (int i = 0; i <= 64; i++) {
                double value = CleanStepMultiple(first + automaticUnit.Value * i, automaticUnit.Value);
                if (value > range.Max + tolerance) break;
                automaticTicks.Add(value);
            }

            return automaticTicks.Count >= 2 ? automaticTicks : new[] { range.Min, range.Max };
        }

        // A unit longer than the axis, as on a logarithmic axis whose bounds lie within one power, leaves the bounds.
        if (majorUnit.Value > span) return new[] { range.Min, range.Max };
        if (ExceedsAxisUnitBudget(range, majorUnit, 32))
            throw new NotSupportedException("The chart major-axis unit exceeds the renderer tick budget.");
        if (range.TickOrigin.HasValue) return GetTicksFrom(range, majorUnit.Value);

        int tickCount = (int)Math.Floor(span / majorUnit.Value) + 1;

        var ticks = new List<double>(tickCount + 1);
        for (int i = 0; i < tickCount; i++) {
            double value = range.Min + majorUnit.Value * i;
            if (value > range.Max) {
                break;
            }

            ticks.Add(value);
        }

        if (ticks.Count == 0 || Math.Abs(ticks[ticks.Count - 1] - range.Max) > Math.Max(0.000001D, Math.Abs(range.Max) * 0.0000001D)) {
            ticks.Add(range.Max);
        }

        return ticks;
    }

    // The multiples of a step counted from a stored end of the axis; an end between two of them has no mark.
    private static IReadOnlyList<double> GetTicksFrom(ValueRange range, double unit) {
        double origin = Math.Max(range.Min, Math.Min(range.Max, range.TickOrigin!.Value));
        int below = (int)Math.Floor((origin - range.Min) / unit + 1E-9D), above = (int)Math.Floor((range.Max - origin) / unit + 1E-9D);
        // A zero stays a zero after the steps are added up.
        double[] ticks = Enumerable.Range(-below, below + above + 1).Select(step => CleanSteppedValue(origin + step * unit, unit))
            .Select(tick => Math.Abs(tick) < unit * 1E-9D ? 0D : tick).ToArray();
        return ticks.Length >= 2 ? ticks : new[] { range.Min, range.Max };
    }

    private static IReadOnlyList<double> GetValueAxisLabelTicks(ValueRange range, double? majorUnit) =>
        GetValueAxisMajorTicks(range, majorUnit);

    private static IReadOnlyList<double> GetValueAxisMinorTicks(ValueRange range, double? minorUnit,
        IReadOnlyList<double> majorTicks, bool automaticWhenVisible = false) {
        if (!minorUnit.HasValue && automaticWhenVisible && majorTicks.Count >= 2) {
            double interval = majorTicks[1] - majorTicks[0];
            // Many major steps get fewer minor ones between them, or none, rather than more than can be told apart.
            if (interval > 0D && !double.IsInfinity(interval))
                minorUnit = new[] { interval / 5D, interval / 2D }.Where(unit => !ExceedsAxisUnitBudget(range, unit, 96)).Select(unit => (double?)unit).FirstOrDefault();
        }
        if (!minorUnit.HasValue || minorUnit.Value <= 0D) {
            return Array.Empty<double>();
        }

        double span = range.Max - range.Min;
        if (span <= 0D) {
            return Array.Empty<double>();
        }

        if (ExceedsAxisUnitBudget(range, minorUnit, 96))
            throw new NotSupportedException("The chart minor-axis unit exceeds the renderer tick budget.");
        if (range.TickOrigin.HasValue)
            return GetTicksFrom(range, minorUnit.Value).Where(value => value > range.Min && value < range.Max && !IsMajorTick(value, majorTicks)).ToArray();

        int tickCount = (int)Math.Floor(span / minorUnit.Value) + 1;

        var ticks = new List<double>(tickCount);
        for (int i = 0; i < tickCount; i++) {
            double value = range.Min + minorUnit.Value * i;
            if (value <= range.Min || value >= range.Max) {
                continue;
            }

            if (IsMajorTick(value, majorTicks)) {
                continue;
            }

            ticks.Add(value);
        }

        return ticks;
    }

    private static bool IsMajorTick(double value, IReadOnlyList<double> majorTicks) {
        for (int i = 0; i < majorTicks.Count; i++) {
            if (Math.Abs(value - majorTicks[i]) <= Math.Max(0.000001D, Math.Abs(majorTicks[i]) * 0.0000001D)) {
                return true;
            }
        }

        return false;
    }

    private static int GetCategorySlotIndex(int categoryIndex, int categoryCount, OfficeChartLayout layout) =>
        layout.ReverseCategoryAxis ? GetLastCategorySlot(categoryCount, layout) - GetSourceSlot(categoryIndex, layout) : GetSourceSlot(categoryIndex, layout);

    private static int GetSourceSlot(int categoryIndex, OfficeChartLayout layout) =>
        layout.PlotDetails?.DateSlots is { } dates ? dates.Slots[categoryIndex] : categoryIndex;

    private static int GetLastCategorySlot(int categoryCount, OfficeChartLayout layout) => GetCategorySlotCount(categoryCount, layout) - 1;

    // A horizontal category axis runs bottom-up, as in Office: the first category sits at the
    // bottom unless the axis is reversed (OOXML maxMin orientation).
    private static int GetHorizontalBarCategorySlotIndex(int categoryIndex, int categoryCount, OfficeChartLayout layout) =>
        layout.ReverseCategoryAxis ? GetSourceSlot(categoryIndex, layout) : GetLastCategorySlot(categoryCount, layout) - GetSourceSlot(categoryIndex, layout);

    private static double GetCategorySlotCenterX(double plotLeft, double slotWidth, int categoryIndex, int categoryCount, OfficeChartLayout layout) =>
        plotLeft + slotWidth * GetCategorySlotIndex(categoryIndex, categoryCount, layout) + slotWidth / 2D;

    private static double GetCategoryPointX(double plotLeft, double step, int categoryIndex, int categoryCount, OfficeChartLayout layout) =>
        plotLeft + step * GetCategorySlotIndex(categoryIndex, categoryCount, layout);

    private static double GetCartesianCategoryPointX(OfficeChartSnapshot snapshot, double plotLeft, double plotWidth,
        int categoryIndex, int categoryCount, OfficeChartLayout layout) {
        // Points sit in the middle of each category slot (OOXML between), as do the
        // category labels, unless the axis puts them on its tick marks (midCat).
        if (!UsesTickMarkCategoryPoints(snapshot, layout)) {
            return GetCategorySlotCenterX(plotLeft, plotWidth / GetCategorySlotCount(categoryCount, layout), categoryIndex, categoryCount, layout);
        }

        int lastSlot = GetLastCategorySlot(categoryCount, layout);
        double step = lastSlot > 0 ? plotWidth / lastSlot : 0D;
        return GetCategoryPointX(plotLeft, step, categoryIndex, categoryCount, layout);
    }

    // OOXML midCat puts every category, bars included, on a tick mark; between centres them in slots.
    // A single category has no tick-mark span, so it is centred, with its label, either way. Nested categories
    // and those of a data table are always centred between their separators.
    private static bool UsesTickMarkCategoryPoints(OfficeChartSnapshot snapshot, OfficeChartLayout layout) =>
        layout.CategoryPointsOnTickMarks && GetCategorySlotCount(snapshot.Data.Categories.Count, layout) > 1 &&
        layout.PlotDetails?.CategoryLevels is not { Joined: false } && !ReplacesCategoryLabels(snapshot, layout);

    private static ValueRange GetFiniteRange(IReadOnlyList<double> values) {
        bool any = false;
        double min = 0D;
        double max = 0D;
        foreach (double value in values) {
            if (double.IsNaN(value) || double.IsInfinity(value)) {
                continue;
            }

            if (!any) {
                min = value;
                max = value;
                any = true;
            } else {
                if (value < min) {
                    min = value;
                }

                if (value > max) {
                    max = value;
                }
            }
        }

        return any ? ExpandFlatRange(min, max) : new ValueRange(0D, 1D);
    }

    private static ValueRange GetRadarValueRange(IReadOnlyList<OfficeSeries> series, bool office) =>
        GetBaselineRange(GetFiniteSeriesRange(series), office);

    private static double ToRadarRadiusRatio(double value, double min, double max) {
        double range = max - min;
        double ratio = range <= 0D ? 0.5D : (value - min) / range;
        if (ratio < 0D) {
            return 0D;
        }

        if (ratio > 1D) {
            return 1D;
        }

        return ratio;
    }

    // Percent-stacked layers keep their fixed bounds only when every merged layer is percent.
    private static ValueRange UnionRanges(IReadOnlyList<ValueRange> ranges) {
        if (ranges.Count == 1) return ranges[0];
        double min = ranges[0].Min;
        double max = ranges[0].Max;
        bool allFixed = ranges[0].IsFixed, mayStartAtZero = ranges[0].MayStartAtZero;
        for (int i = 1; i < ranges.Count; i++) {
            min = Math.Min(min, ranges[i].Min);
            max = Math.Max(max, ranges[i].Max);
            allFixed &= ranges[i].IsFixed;
            mayStartAtZero |= ranges[i].MayStartAtZero;
        }

        ValueRange union = ExpandFlatRange(min, max);
        return allFixed ? union.AsFixed() : mayStartAtZero ? GetBaselineRange(union, office: true) : union;
    }

    private static ValueRange ExpandFlatRange(double min, double max) {
        if (max > min) {
            return new ValueRange(min, max);
        }

        double padding = Math.Abs(min) > 1D ? Math.Abs(min) * 0.1D : 1D;
        return new ValueRange(min - padding, max + padding) { SingleValue = min };
    }

    private readonly struct ValueRange {
        public ValueRange(double min, double max) : this(min, max, null, isFixed: false, isResolved: false) {
        }

        public ValueRange(double min, double max, double? autoMajorUnit, bool isFixed, bool isResolved) {
            Min = min;
            Max = max;
            AutoMajorUnit = autoMajorUnit;
            IsFixed = isFixed;
            IsResolved = isResolved;
        }

        public double Min { get; }
        public double Max { get; }

        /// <summary>Round major unit chosen for automatic bounds; null when the axis has none yet.</summary>
        public double? AutoMajorUnit { get; }

        /// <summary>Bounds that must not be widened, such as the 0-100 % range of percent-stacked data.</summary>
        public bool IsFixed { get; }

        /// <summary>The range already went through <see cref="ApplyValueAxisScale"/>.</summary>
        public bool IsResolved { get; }

        /// <summary>Whether the axis is logarithmic and marked at each power, counted from its source minimum.</summary>
        public bool PowerTicks { get; private init; }

        /// <summary>Whether the source minimum is the plotted maximum, as on a reversed axis.</summary>
        public bool PowersFromMax { get; private init; }

        /// <summary>How many powers lie between two marks of a logarithmic axis.</summary>
        public double PowerStep { get; private init; }

        /// <summary>The value the range was widened around, when all values are the same.</summary>
        public double? SingleValue { get; init; }

        /// <summary>Whether an automatic axis of these values starts at zero unless they lie close together.</summary>
        public bool MayStartAtZero { get; init; }

        /// <summary>The stored end of the axis its steps are counted from.</summary>
        public double? TickOrigin { get; init; }

        public ValueRange WithPowerTicks(bool fromMax, double step) => this with { PowerTicks = true, PowersFromMax = fromMax, PowerStep = step };

        /// <summary>The same axis in the opposite direction, whose values are plotted negated.</summary>
        public ValueRange Mirror() => new(-Max, -Min, AutoMajorUnit, IsFixed, IsResolved) {
            PowerTicks = PowerTicks, PowersFromMax = !PowersFromMax, PowerStep = PowerStep,
            SingleValue = -SingleValue, MayStartAtZero = MayStartAtZero, TickOrigin = -TickOrigin
        };

        public ValueRange AsFixed() => new(Min, Max, AutoMajorUnit, isFixed: true, IsResolved);
    }
}
