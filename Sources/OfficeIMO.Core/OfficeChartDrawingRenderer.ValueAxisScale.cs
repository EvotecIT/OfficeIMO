namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // A logarithmic or reversed value axis is drawn by plotting each value at log(v) and/or -v on an
    // ordinary linear axis. Ticks, gridlines, bars, lines and crossings then need no special cases;
    // labels restate a plotted value as the source value. The secondary value axis is scaled the same way
    // through its own settings; radar and radial axes stay linear.
    private static OfficeChartSnapshot ApplyValueAxisScales(OfficeChartSnapshot snapshot) {
        OfficeChartLayout layout = snapshot.Layout;
        OfficeChartType kind = snapshot.ChartType;
        if (IsPieChart(kind) || IsDoughnutChart(kind) || IsRadarChart(kind) || kind == OfficeChartType.Funnel || IsHierarchyChart(kind)) return snapshot;
        bool horizontalBars = IsBarChart(kind);
        bool scatter = IsScatterChart(kind);
        // The axis holding the series values, and for scatter charts the X axis.
        bool valueOnHorizontal = horizontalBars;
        bool transformValues = HasScale(layout, valueOnHorizontal);
        bool transformX = scatter && HasScale(layout, horizontal: true);
        OfficeChartLayout? secondaryScale = GetSecondaryScaleLayout(layout, valueOnHorizontal);
        bool transformSecondary = secondaryScale != null && snapshot.Data.Series.Any(item => item.AxisGroup == OfficeChartAxisGroup.Secondary);
        if (!transformValues && !transformX && !transformSecondary) return snapshot;

        Func<double, double>? toPlot = transformValues ? GetPlottingTransform(layout, valueOnHorizontal) : null;
        Func<double, double>? toSource = transformValues ? GetSourceTransform(layout, valueOnHorizontal) : null;
        Func<double, double>? xToPlot = transformX ? GetPlottingTransform(layout, horizontal: true) : null;
        Func<double, double>? xToSource = transformX ? GetSourceTransform(layout, horizontal: true) : null;
        Func<double, double>? secondaryToPlot = transformSecondary ? GetPlottingTransform(secondaryScale!, valueOnHorizontal) : null;
        Func<double, double>? secondaryToSource = transformSecondary ? GetSourceTransform(secondaryScale!, valueOnHorizontal) : null;
        IReadOnlyList<double> sharedX = GetScatterXValues(snapshot.Data.Categories);

        var series = new List<OfficeSeries>(snapshot.Data.Series.Count);
        foreach (OfficeSeries current in snapshot.Data.Series) {
            bool secondary = current.AxisGroup == OfficeChartAxisGroup.Secondary;
            bool bubble = current.BubbleSizes != null;
            OfficeChartLayout valueScale = secondary ? secondaryScale ?? layout : layout;
            Func<double, double>? valueToPlot = secondary ? secondaryToPlot : toPlot;
            // The bubbles of a chart made directly are measured against the plotted values, so they are not drawn on a logarithmic axis.
            if (bubble && layout.PlotDetails?.OfficeAxisSteps != true && ((valueToPlot != null && GetLogBase(valueScale, valueOnHorizontal).HasValue) ||
                    (xToPlot != null && layout.HorizontalAxisLogBase.HasValue)))
                throw new NotSupportedException("A bubble series cannot be drawn on a logarithmic axis.");
            bool values = valueToPlot != null;
            bool xValues = xToPlot != null;
            if (!values && !xValues) {
                series.Add(current);
                continue;
            }

            IReadOnlyList<double> plotted = values ? current.Values.Select(valueToPlot!).ToArray() : current.Values;
            // Without its own X values a point takes its category's X, and a point past the categories has none,
            // as on a linear axis.
            IReadOnlyList<double>? sourceX = xValues ? current.XValues ?? Enumerable.Range(0, current.Values.Count)
                .Select(index => index < sharedX.Count ? sharedX[index] : double.NaN).ToArray() : null;
            IReadOnlyList<double>? plottedX = xValues ? sourceX!.Select(xToPlot!).ToArray() : current.XValues;
            series.Add(current.WithPlottedValues(plotted, plottedX, values ? secondary ? secondaryToSource : toSource : null,
                xValues ? xToSource : null, values ? current.Values : null, sourceX, xValues ? xToPlot : null, valueToPlot));
        }

        OfficeChartLayout plottingLayout = layout;
        bool office = layout.PlotDetails?.OfficeAxisSteps == true;
        bool bubbles = office && series.Any(item => item.BubbleSizes != null);
        IEnumerable<double> primaryValues = transformValues ? GetScaledValues(snapshot, series, layout, valueOnHorizontal, toPlot!, OfficeChartAxisGroup.Primary) : Array.Empty<double>();
        IEnumerable<double> secondaryValues = transformSecondary
            ? GetScaledValues(snapshot, series, secondaryScale!, valueOnHorizontal, secondaryToPlot!, OfficeChartAxisGroup.Secondary) : Array.Empty<double>();
        // Beside a deleted axis both groups share the scale of the other one, each in its own direction.
        if (GetOnlyValueAxis(layout).HasValue && transformValues && transformSecondary) {
            double sign = IsReversedValueAxis(layout, valueOnHorizontal) == layout.SecondaryValueAxis!.IsReversed ? 1D : -1D;
            (primaryValues, secondaryValues) = (primaryValues.Concat(secondaryValues.Select(value => sign * value)).ToArray(),
                secondaryValues.Concat(primaryValues.Select(value => sign * value)).ToArray());
        }
        if (transformValues) plottingLayout = RestateAxis(plottingLayout, valueOnHorizontal, office, bubbles, primaryValues);
        // A logarithmic X axis is bounded by the plotted points and the trendline forecasts that reach past them.
        if (transformX) plottingLayout = RestateAxis(plottingLayout, horizontal: true, office, bubbles, series.Where(item => item.SourceXValue != null)
            .SelectMany(item => item.XValues!.Concat(GetForecastXExtents(item, item.XValues!)).Concat(GetErrorBarExtents(item, xBars: true))));
        if (transformSecondary) {
            OfficeChartLayout restated = RestateAxis(secondaryScale!, valueOnHorizontal, office, bubbles: false, secondaryValues);
            // As on the primary axis, the shares of 100% stacks are already added up when the axis is logarithmic.
            string? secondaryFormat = layout.SecondaryValueAxis!.LogBase.HasValue && snapshot.Data.Series.Where(item => item.AxisGroup == OfficeChartAxisGroup.Secondary)
                .All(item => IsPercentKind(GetEffectiveSeriesKind(snapshot, item))) ? "0%" : null;
            plottingLayout = plottingLayout with { SecondaryValueAxis = valueOnHorizontal
                ? layout.SecondaryValueAxis!.WithPlottingScale(restated.HorizontalAxisMinimum, restated.HorizontalAxisMaximum,
                    restated.HorizontalAxisMajorUnit, restated.HorizontalAxisMinorUnit, secondaryFormat)
                : layout.SecondaryValueAxis!.WithPlottingScale(restated.VerticalAxisMinimum, restated.VerticalAxisMaximum,
                    restated.VerticalAxisMajorUnit, restated.VerticalAxisMinorUnit, secondaryFormat) };
        }
        // The shares of a 100% stack are already added up on a logarithmic axis.
        if (IsPercentKind(kind) && series.Any(item => item.StackBases != null) &&
            !series.Any(item => item.StackBases == null && IsPercentKind(GetEffectiveSeriesKind(snapshot, item)))) {
            kind = GetPlainStackKind(kind);
            plottingLayout = plottingLayout with { AxisNumberFormat = plottingLayout.AxisNumberFormat ?? "0%" };
        }
        return new OfficeChartSnapshot(kind, new OfficeChartData(snapshot.Data.Categories, series)) {
            Name = snapshot.Name,
            Title = snapshot.Title,
            Width = snapshot.Width,
            Height = snapshot.Height,
            Style = snapshot.Style,
            Layout = plottingLayout,
            BubbleScalePercent = snapshot.BubbleScalePercent,
            BubbleSizeMode = snapshot.BubbleSizeMode,
            RadialLayout = snapshot.RadialLayout
        };
    }

    // The scaled values of one axis group, with stacked series restacked on a logarithmic axis; they set its bounds.
    private static IEnumerable<double> GetScaledValues(OfficeChartSnapshot snapshot, List<OfficeSeries> series,
        OfficeChartLayout scale, bool horizontal, Func<double, double> toPlot, OfficeChartAxisGroup group) {
        IReadOnlyList<double> stackTotals = GetLogBase(scale, horizontal).HasValue
            ? RestackOnLogarithmicAxis(snapshot, series, toPlot, group)
            : Array.Empty<double>();
        // Error bars widen the axis to their reach, as on a linear axis.
        return series.Where(item => item.SourceValue != null && IsInAxisGroup(item, group))
            .SelectMany(item => item.Values.Concat(GetErrorBarExtents(item, xBars: false))).Concat(stackTotals).ToArray();
    }

    private static bool IsInAxisGroup(OfficeSeries series, OfficeChartAxisGroup group) =>
        (series.AxisGroup == OfficeChartAxisGroup.Secondary) == (group == OfficeChartAxisGroup.Secondary);

    // The secondary value axis's scale as a layout whose value axis on the given side carries it, or null when
    // the chart has no logarithmic or reversed secondary axis.
    private static OfficeChartLayout? GetSecondaryScaleLayout(OfficeChartLayout layout, bool horizontal) {
        OfficeChartValueAxisLayout? axis = layout.SecondaryValueAxis;
        if (axis == null || (!axis.LogBase.HasValue && !axis.IsReversed)) return null;
        return new OfficeChartLayout() {
            HorizontalAxisMinimum = horizontal ? axis.Minimum : null,
            HorizontalAxisMaximum = horizontal ? axis.Maximum : null,
            HorizontalAxisMajorUnit = horizontal ? axis.MajorUnit : null,
            HorizontalAxisMinorUnit = horizontal ? axis.MinorUnit : null,
            VerticalAxisMinimum = horizontal ? null : axis.Minimum,
            VerticalAxisMaximum = horizontal ? null : axis.Maximum,
            VerticalAxisMajorUnit = horizontal ? null : axis.MajorUnit,
            VerticalAxisMinorUnit = horizontal ? null : axis.MinorUnit,
            HorizontalAxisLogBase = horizontal ? axis.LogBase : null,
            VerticalAxisLogBase = horizontal ? null : axis.LogBase,
            ReverseHorizontalValueAxis = horizontal && axis.IsReversed,
            ReverseVerticalValueAxis = !horizontal && axis.IsReversed
        };
    }

    // The transform from source to plotted values for a series' value axis.
    private static Func<double, double> GetSeriesPlottingTransform(OfficeChartLayout layout, OfficeSeries series, bool horizontal) =>
        series.AxisGroup == OfficeChartAxisGroup.Secondary && GetSecondaryScaleLayout(layout, horizontal) is OfficeChartLayout secondary
            ? GetPlottingTransform(secondary, horizontal)
            : GetPlottingTransform(layout, horizontal);

    // Office adds stacked values before it scales them. Each stacked series is replotted as the steps between its
    // scaled running totals, each with the total it starts from, and its labels keep the source values. Areas start
    // at 1, where a logarithmic axis has its zero, and Office starts bars at the end of the axis. It leaves negative
    // values out, together with the first positive value above them. Returns the scaled totals, which set the axis bounds.
    private static IReadOnlyList<double> RestackOnLogarithmicAxis(OfficeChartSnapshot snapshot, List<OfficeSeries> series,
        Func<double, double> toPlot, OfficeChartAxisGroup group) {
        var totals = new List<double>();
        var sums = new Dictionary<OfficeChartType, double[]>();
        var runningByKind = new Dictionary<OfficeChartType, double[]>();
        var belowZeroByKind = new Dictionary<OfficeChartType, bool[]>();
        // Below the end of every axis, to which bars are cut.
        double floor = toPlot(1D / 1024D) < 0D ? -1E6D : 1E6D;
        int length = snapshot.Data.Series.Count == 0 ? 0 : snapshot.Data.Series.Max(item => item.Values.Count);
        for (int index = 0; index < series.Count; index++) {
            OfficeSeries plotted = series[index];
            if (plotted.SourceValue == null || !IsInAxisGroup(plotted, group)) continue;
            OfficeChartType kind = GetEffectiveSeriesKind(snapshot, plotted);
            bool percent = IsPercentKind(kind);
            if (!percent && !IsStackedBarOrColumnChart(kind) && !IsStackedLineChart(kind) && !IsStackedAreaChart(kind)) continue;

            IReadOnlyList<double> source = snapshot.Data.Series[index].Values;
            bool bars = IsBarOrColumnKind(kind);
            if (!runningByKind.TryGetValue(kind, out double[]? running)) {
                runningByKind[kind] = running = new double[length];
                belowZeroByKind[kind] = new bool[length];
            }
            bool[] belowZero = belowZeroByKind[kind];
            var steps = new double[source.Count];
            var bases = new double[source.Count];
            for (int point = 0; point < source.Count; point++) {
                double value = source[point];
                if (!IsFiniteChartValue(value)) {
                    steps[point] = double.NaN;
                    continue;
                }

                if (value < 0D) {
                    if (percent || !bars)
                        throw new NotSupportedException("A stacked series with negative values cannot be drawn on a logarithmic value axis.");
                    steps[point] = double.NaN;
                    belowZero[point] |= running[point] == 0D;
                    continue;
                }
                double below = running[point];
                double total = below + value;
                if (total == 0D) continue;
                double sum = percent ? GetStackSum(point) : 1D;
                double top = toPlot(total / sum);
                bases[point] = below > 0D ? toPlot(below / sum) : bars && (percent || IsOfficeChart(snapshot.Layout)) ? floor : 0D;
                steps[point] = below == 0D && belowZero[point] ? double.NaN : top - bases[point];
                running[point] = total;
                totals.Add(top);
                // The bottom of the stack, at 1, stays on the axis so the lowest segments are not cut off.
                if (below == 0D) totals.Add(0D);
            }

            series[index] = plotted.WithStackedSteps(steps, bases, source, GetPlainStackKind(kind));

            double GetStackSum(int point) {
                if (!sums.TryGetValue(kind, out double[]? values)) {
                    sums[kind] = values = new double[length];
                    foreach (OfficeSeries item in snapshot.Data.Series) {
                        if (!IsInAxisGroup(item, group) || GetEffectiveSeriesKind(snapshot, item) != kind) continue;
                        for (int i = 0; i < item.Values.Count; i++)
                            if (TryGetSeriesValue(item, i, out double number)) values[i] += number;
                    }
                }
                return values[point];
            }
        }

        return totals;
    }

    private static bool IsBarOrColumnKind(OfficeChartType kind) => IsStackedBarOrColumnChart(kind) || IsPercentStackedBarOrColumnChart(kind);

    private static OfficeChartType GetPlainStackKind(OfficeChartType kind) => kind switch {
        OfficeChartType.ColumnStacked100 => OfficeChartType.ColumnStacked,
        OfficeChartType.BarStacked100 => OfficeChartType.BarStacked,
        OfficeChartType.LineStacked100 => OfficeChartType.LineStacked,
        OfficeChartType.AreaStacked100 => OfficeChartType.AreaStacked,
        _ => kind
    };

    private static bool HasScale(OfficeChartLayout layout, bool horizontal) =>
        GetLogBase(layout, horizontal).HasValue || IsReversedValueAxis(layout, horizontal);

    private static double? GetLogBase(OfficeChartLayout layout, bool horizontal) =>
        horizontal ? layout.HorizontalAxisLogBase : layout.VerticalAxisLogBase;

    private static bool IsReversedValueAxis(OfficeChartLayout layout, bool horizontal) =>
        horizontal ? layout.ReverseHorizontalValueAxis : layout.ReverseVerticalValueAxis;

    private static Func<double, double> GetPlottingTransform(OfficeChartLayout layout, bool horizontal) {
        double? logBase = GetLogBase(layout, horizontal);
        double sign = IsReversedValueAxis(layout, horizontal) ? -1D : 1D;
        if (!logBase.HasValue) return value => sign * value;
        double logOfBase = Math.Log(logBase.Value);
        return value => value > 0D && IsFiniteChartValue(value) ? sign * Math.Log(value) / logOfBase : double.NaN;
    }

    private static Func<double, double> GetSourceTransform(OfficeChartLayout layout, bool horizontal) {
        double? logBase = GetLogBase(layout, horizontal);
        double sign = IsReversedValueAxis(layout, horizontal) ? -1D : 1D;
        // Adding zero turns the -0 of a negated zero into 0, so the label reads "0".
        if (!logBase.HasValue) return value => sign * value + 0D;
        double logBaseValue = logBase.Value;
        // Powers are rounded to 12 significant digits so 10^2 labels as 100, not 99.99999999999997.
        // A power past the largest number keeps a readable label.
        return value => RoundSignificant(Math.Min(double.MaxValue, Math.Pow(logBaseValue, sign * value)));
    }

    private static double RoundSignificant(double value) {
        if (value == 0D || !IsFiniteChartValue(value)) return value;
        double scale = Math.Pow(10D, 11 - Math.Floor(Math.Log10(Math.Abs(value))));
        return double.IsInfinity(scale) || double.IsInfinity(value * scale) ? value : Math.Round(value * scale) / scale;
    }

    // Restates explicit bounds and the perpendicular axis's crossing in plotting space. A logarithmic axis
    // spans whole powers of its base with one major tick per power unless the source sets its bounds. Office always includes 1, where the axes cross.
    private static OfficeChartLayout RestateAxis(OfficeChartLayout layout, bool horizontal, bool office, bool bubbles, IEnumerable<double> plottedValues) {
        Func<double, double> toPlot = GetPlottingTransform(layout, horizontal);
        bool reversed = IsReversedValueAxis(layout, horizontal);
        bool logarithmic = GetLogBase(layout, horizontal).HasValue;
        double? minimum = horizontal ? layout.HorizontalAxisMinimum : layout.VerticalAxisMinimum;
        double? maximum = horizontal ? layout.HorizontalAxisMaximum : layout.VerticalAxisMaximum;
        double? majorUnit = horizontal ? layout.HorizontalAxisMajorUnit : layout.VerticalAxisMajorUnit;
        double? minorUnit = horizontal ? layout.HorizontalAxisMinorUnit : layout.VerticalAxisMinorUnit;
        OfficeChartAxisCrossingPosition crossing = horizontal ? layout.VerticalAxisCrossingPosition : layout.HorizontalAxisCrossingPosition;
        double? crossesAt = horizontal ? layout.VerticalAxisCrossesAt : layout.HorizontalAxisCrossesAt;

        double? plotMinimum = minimum.HasValue ? ToFinite(toPlot(minimum.Value)) : null;
        double? plotMaximum = maximum.HasValue ? ToFinite(toPlot(maximum.Value)) : null;
        if (reversed) (plotMinimum, plotMaximum) = (plotMaximum, plotMinimum);
        if (logarithmic) {
            double[] finite = plottedValues.Where(IsFiniteChartValue).ToArray();
            double low = finite.Length == 0 ? 0D : finite.Min();
            double high = finite.Length == 0 ? 1D : finite.Max();
            if (bubbles) {
                // Office ends an automatic axis of bubbles past the largest value, by the powers up to that value.
                if (reversed) plotMinimum ??= low - Math.Abs(Math.Floor(low));
                else plotMaximum ??= high + Math.Abs(Math.Ceiling(high));
            }
            if (office) {
                low = Math.Min(0D, low);
                high = Math.Max(0D, high);
            }
            plotMinimum ??= Math.Floor(low);
            plotMaximum ??= Math.Ceiling(high);
            if (plotMaximum <= plotMinimum) plotMaximum = plotMinimum + 1D;
            majorUnit = 1D;
            minorUnit = null;
        }

        if (crossesAt.HasValue) crossesAt = ToFinite(toPlot(crossesAt.Value));
        if (reversed && crossing == OfficeChartAxisCrossingPosition.Maximum) crossing = OfficeChartAxisCrossingPosition.Minimum;
        else if (reversed && crossing == OfficeChartAxisCrossingPosition.Minimum) crossing = OfficeChartAxisCrossingPosition.Maximum;
        return layout.WithPlottingScale(horizontal, plotMinimum, plotMaximum, majorUnit, minorUnit, crossing, crossesAt);
    }

    private static double? ToFinite(double value) => IsFiniteChartValue(value) ? value : null;

    // An axis tick restated as the value its label shows.
    private static double GetAxisSourceValue(double plotted, OfficeChartLayout layout, bool horizontal) =>
        HasScale(layout, horizontal) ? GetSourceTransform(layout, horizontal)(plotted) : plotted;

    // Office draws the minor ticks of a logarithmic axis at 2, 3 ... 9 times each power of the base.
    private static IReadOnlyList<double>? GetLogarithmicMinorTicks(OfficeChartLayout layout, bool horizontal, ValueRange range) {
        double? logBase = GetLogBase(layout, horizontal);
        if (!logBase.HasValue) return null;
        bool reversed = IsReversedValueAxis(layout, horizontal);
        double sign = reversed ? -1D : 1D;
        double logOfBase = Math.Log(logBase.Value);
        var ticks = new List<double>();
        int first = (int)Math.Floor(Math.Min(sign * range.Min, sign * range.Max));
        int last = (int)Math.Ceiling(Math.Max(sign * range.Min, sign * range.Max));
        for (int power = first; power < last && ticks.Count < 512; power++) {
            for (int multiple = 2; multiple < logBase.Value && multiple <= 9 && ticks.Count < 512; multiple++) {
                double plotted = sign * (power + Math.Log(multiple) / logOfBase);
                if (plotted > range.Min && plotted < range.Max) ticks.Add(plotted);
            }
        }
        ticks.Sort();
        return ticks;
    }
}
