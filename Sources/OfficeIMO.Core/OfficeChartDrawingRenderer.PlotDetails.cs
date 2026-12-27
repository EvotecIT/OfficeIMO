namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private const int CurveSegments = 16;
    private const int MaximumCurvePoints = 4096;

    /// <summary>The highest, first and last plotted value of each category, NaN where there is none.</summary>
    private sealed class CategoryValues {
        internal CategoryValues(int count) {
            Highest = Enumerable.Repeat(double.NaN, count).ToArray();
            First = Highest.ToArray();
            Last = Highest.ToArray();
        }

        internal double[] Highest { get; }
        internal double[] First { get; }
        internal double[] Last { get; }

        internal void Add(int category, double value, bool firstSeries = false, bool lastSeries = false) {
            if (double.IsNaN(Highest[category]) || value > Highest[category]) Highest[category] = value;
            if (firstSeries) First[category] = value;
            if (lastSeries) Last[category] = value;
        }
    }

    /// <summary>Replaces each run of plotted points by a curve through them; gaps stay gaps.</summary>
    private static List<OfficePoint> CreateSmoothLine(IReadOnlyList<OfficePoint> points, IReadOnlyList<bool>? plotted, out List<bool> visible) {
        var curve = new List<OfficePoint>();
        visible = new List<bool>();
        int steps = Math.Max(1, Math.Min(CurveSegments, MaximumCurvePoints / Math.Max(1, points.Count)));
        int start = 0;
        while (start < points.Count) {
            if (plotted != null && !plotted[start]) {
                start++;
                continue;
            }
            int end = start;
            while (end + 1 < points.Count && (plotted == null || plotted[end + 1])) end++;
            for (int index = start; index < end; index++) {
                OfficePoint from = points[index], to = points[index + 1];
                // The curve leaves its first point and reaches its last one along the straight line to the neighbour.
                OfficePoint before = index > start ? points[index - 1] : new OfficePoint(2D * from.X - to.X, 2D * from.Y - to.Y);
                OfficePoint after = index + 2 <= end ? points[index + 2] : new OfficePoint(2D * to.X - from.X, 2D * to.Y - from.Y);
                for (int step = 0; step < steps; step++) {
                    double t = step / (double)steps;
                    curve.Add(new OfficePoint(Interpolate(before.X, from.X, to.X, after.X, t), Interpolate(before.Y, from.Y, to.Y, after.Y, t)));
                    visible.Add(true);
                }
            }
            curve.Add(points[end]);
            visible.Add(true);
            // A point that is not plotted keeps the next run apart.
            curve.Add(points[end]);
            visible.Add(false);
            start = end + 1;
        }
        return curve;

        // The cubic through both points whose slope at each point follows its two neighbours.
        static double Interpolate(double before, double from, double to, double after, double t) {
            double startSlope = (to - before) / 2D, endSlope = (after - from) / 2D, change = to - from;
            return from + t * (startSlope + t * (3D * change - 2D * startSlope - endSlope + t * (startSlope + endSlope - 2D * change)));
        }
    }

    private static void AddDropLines(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartPointStyle line, IReadOnlyList<double> highest,
        double plotLeft, double plotTop, double plotWidth, double plotHeight, ValueRange range, OfficeChartStyle style, OfficeChartLayout layout) {
        double axisY = ToPlotY(GetClusteredBarBaseline(layout, horizontalBars: false, range), range.Min, range.Max, plotTop, plotHeight);
        for (int category = 0; category < highest.Count; category++) {
            if (double.IsNaN(highest[category])) continue;
            double x = GetCartesianCategoryPointX(snapshot, plotLeft, plotWidth, category, highest.Count, layout);
            double y = ToPlotY(ClampValueToRange(highest[category], range.Min, range.Max), range.Min, range.Max, plotTop, plotHeight);
            AddDecorationLine(drawing, line, style, new OfficePoint(x, y), new OfficePoint(x, axisY));
        }
    }

    private static void AddDecorationLine(OfficeDrawing drawing, OfficeChartPointStyle line, OfficeChartStyle style, OfficePoint from, OfficePoint to) =>
        AddPointLine(drawing, new[] { from, to }, line.OutlineColor ?? style.TextColor, line.OutlineWidth?.ToPoints() ?? 0.75D, cap: line.OutlineCap);

    private static void AddUpDownBars(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartUpDownBars bars, CategoryValues values,
        double plotLeft, double plotTop, double plotWidth, double plotHeight, ValueRange range, OfficeChartLayout layout, bool reversed) {
        int count = values.First.Length;
        int intervals = GetCategoryIntervals(snapshot, layout);
        double width = Math.Max(1D, plotWidth / intervals / (1D + bars.GapWidthPercent / 100D));
        for (int category = 0; category < count; category++) {
            double first = values.First[category], last = values.Last[category];
            if (double.IsNaN(first) || double.IsNaN(last)) continue;
            // A bar beyond the axis limits is not visible.
            if (Math.Max(first, last) < range.Min || Math.Min(first, last) > range.Max) continue;
            double x = GetCartesianCategoryPointX(snapshot, plotLeft, plotWidth, category, count, layout);
            double y1 = ToPlotY(ClampValueToRange(first, range.Min, range.Max), range.Min, range.Max, plotTop, plotHeight);
            double y2 = ToPlotY(ClampValueToRange(last, range.Min, range.Max), range.Min, range.Max, plotTop, plotHeight);
            // A reversed axis plots negated values. Equal values leave a flat down bar.
            bool rises = reversed ? last < first : last > first;
            AddStyledPointShape(drawing, OfficeShape.Rectangle(width, Math.Max(0.5D, Math.Abs(y2 - y1))), x - width / 2D, Math.Min(y1, y2),
                OfficeColor.White, rises ? bars.Up : bars.Down, null, 0.75D);
        }
    }

    /// <summary>Joins the end of each stacked segment to the same series in the next category.</summary>
    /// <param name="drawing">The plot to draw on.</param>
    /// <param name="stack">The series of one stack in stacking order.</param>
    /// <param name="totals">The totals of a 100% stack, or null.</param>
    /// <param name="categoryCount">The number of categories.</param>
    /// <param name="line">The line's paint.</param>
    /// <param name="style">The chart style that supplies an automatic colour.</param>
    /// <param name="waterfall">The totals of a waterfall chart, whose lines lead to the start of the next change or the end of a total.</param>
    /// <param name="getBar">Returns both edges of the stack's bar in a category, along the category axis.</param>
    /// <param name="toPlot">Maps a stacked value to its position along the value axis.</param>
    /// <param name="horizontal">Whether bars run from left to right.</param>
    /// <param name="bounds">The plot, which cuts the lines at its edges.</param>
    private static void AddSeriesLines(OfficeDrawing drawing, IReadOnlyList<OfficeSeries> stack, PercentStackedTotals? totals, int categoryCount,
        OfficeChartPointStyle line, OfficeChartStyle style, OfficeChartWaterfall? waterfall, Func<int, (double Start, double End)> getBar, Func<double, double> toPlot, bool horizontal, ChartPlotBounds bounds) {
        var positive = new double[categoryCount];
        var negative = new double[categoryCount];
        for (int index = 0; index < stack.Count; index++) {
            if (waterfall?.HasLines(index) == false) continue;
            OfficeSeries series = stack[index];
            double? previous = null;
            int previousCategory = 0;
            for (int category = 0; category < categoryCount; category++) {
                if (!TryGetSeriesValue(series, category, out double value)) {
                    // The line of a waterfall goes on across a missing value.
                    if (waterfall == null) previous = null;
                    continue;
                }
                if (totals.HasValue) value = NormalizePercentStackedValue(totals.Value, category, value);
                double end = series.StackBases != null ? series.StackBases[category] + value : value >= 0D ? positive[category] += value : negative[category] += value;
                double position = toPlot(end);
                if (previous.HasValue) {
                    double target = waterfall?.IsTotal(index, category) == false ? toPlot(series.StackBases![category]) : position;
                    (double fromStart, double fromEnd) = getBar(previousCategory);
                    (double toStart, double toEnd) = getBar(category);
                    double from = fromStart < toStart ? fromEnd : fromStart, to = fromStart < toStart ? toStart : toEnd;
                    if (TryClipToPlot(horizontal ? new OfficePoint(previous.Value, from) : new OfficePoint(from, previous.Value),
                            horizontal ? new OfficePoint(target, to) : new OfficePoint(to, target), bounds, out OfficePoint start, out OfficePoint finish))
                        AddDecorationLine(drawing, line, style, start, finish);
                }
                previous = position;
                previousCategory = category;
            }
        }
    }

    /// <summary>Draws a pie whose last slice is detailed in a smaller pie or stacked bar on its right.</summary>
    private static void AddPieWithSecondPlot(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartSecondPlot second,
        IReadOnlyList<int> moved, OfficeSeries values, double total, double scale, double centerX, double centerY, double availableRadius,
        double visualWidth, double labelScale, OfficeChartStyle style, OfficeChartLayout layout) {
        const double otherAngle = 0D;
        IReadOnlyList<string> categories = FormatCategoryNames(snapshot, layout);
        double size = second.SizePercent / 100D;
        double secondWidth = second.Bars ? size / 2D : size;
        // The gap width is a share of the first pie's radius for a second pie, and of half of it for a bar.
        double gap = second.GapWidthPercent / (second.Bars ? 400D : 200D);
        double radius = Math.Min(availableRadius, Math.Max(visualWidth / 2D, visualWidth - OfficeBubblePlotMargin) / 2D / (1D + gap + secondWidth));
        if (size > 1D) radius = Math.Min(radius, availableRadius / size);
        radius *= labelScale;
        if (!(radius > 0D)) return;
        var labels = new List<OfficeSliceLabel>();
        double left = centerX - radius * (1D + gap + secondWidth);
        double mainX = left + radius;
        double secondLeft = left + radius * 2D * (1D + gap);
        double secondRadius = radius * size;

        double Ratio(int index) => TryGetSeriesValue(values, index, out double value) && value > 0D ? value / scale / total : 0D;
        double other = moved.Sum(Ratio);
        if (!(other > 0D)) return;
        double otherSweep = other * Math.PI * 2D;

        if (second.ShowConnectors) {
            double edge = Math.Min(otherSweep / 2D, Math.PI / 2D);
            double fromX = Math.Cos(edge) * radius, fromY = Math.Sin(edge) * radius;
            double targetX = secondLeft - mainX, targetY = secondRadius;
            if (!second.Bars) {
                // The lines touch the second pie as tangents.
                double centerDistance = targetX + secondRadius - fromX;
                double distance = Math.Sqrt(centerDistance * centerDistance + fromY * fromY);
                double turn = Math.Atan2(fromY, -centerDistance) - Math.Acos(Math.Min(1D, secondRadius / distance));
                targetX += secondRadius * (1D + Math.Cos(turn));
                targetY = secondRadius * Math.Sin(turn);
            }
            foreach (int side in new[] { -1, 1 })
                AddDecorationLine(drawing, second.Connector ?? new OfficeChartPointStyle(), style,
                    new OfficePoint(mainX + fromX, centerY + side * fromY), new OfficePoint(mainX + targetX, centerY + side * targetY));
        }

        double start = otherAngle + otherSweep / 2D;
        for (int index = 0; index < categories.Count; index++) {
            if (moved.Contains(index)) continue;
            double ratio = Ratio(index), sweep = ratio * Math.PI * 2D;
            AddPieSlice(drawing, mainX, centerY, radius, start, sweep, GetPointColor(style, values, index), GetPointStyle(values, index), separated: false);
            AddSliceLabel(index, ratio, mainX, radius, start, sweep);
            start += sweep;
        }
        // The combined slice is the point after the last category.
        OfficeChartPointStyle? otherStyle = OfficeChartPointStyle.Inherit(second.CombinedSlice, values.SeriesStyle);
        OfficeColor otherColor = otherStyle?.FillColor ?? GetPointColor(style, values, categories.Count);
        AddPieSlice(drawing, mainX, centerY, radius, otherAngle - otherSweep / 2D, otherSweep, otherColor, otherStyle, separated: false);
        QueueOfficeSliceLabel(labels, drawing, snapshot, layout, style, values, 0, categories.Count, "Other", other, mainX, centerY, radius, 0D,
            start, otherSweep, other * total * scale);

        // The second pie continues where the combined slice ends.
        double angle = otherAngle + otherSweep / 2D, top = centerY - secondRadius;
        foreach (int index in moved) {
            double ratio = Ratio(index), share = ratio / other;
            OfficeColor color = GetPointColor(style, values, index);
            if (second.Bars) {
                double height = share * secondRadius * 2D;
                if (height > 0D) AddStyledPointShape(drawing, OfficeShape.Rectangle(secondRadius, height), secondLeft, top, color, GetPointStyle(values, index), null, 0D);
                if (TryGetSeriesValue(values, index, out _))
                    AddOfficeSegmentLabel(drawing, snapshot, layout, style, values, index, categories[index], ratio, secondLeft, top, secondRadius, height);
                top += height;
            } else {
                double sweep = share * Math.PI * 2D;
                AddPieSlice(drawing, secondLeft + secondRadius, centerY, secondRadius, angle, sweep, color, GetPointStyle(values, index), separated: false);
                AddSliceLabel(index, ratio, secondLeft + secondRadius, secondRadius, angle, sweep);
                angle += sweep;
            }
        }
        DrawOfficeSliceLabels(drawing, labels);

        // A category of zero has no slice but keeps its label.
        void AddSliceLabel(int index, double ratio, double x, double sliceRadius, double from, double sweep) {
            if (TryGetSeriesValue(values, index, out _))
                QueueOfficeSliceLabel(labels, drawing, snapshot, layout, style, values, 0, index, categories[index], ratio, x, centerY, sliceRadius, 0D, from, sweep);
        }
    }
}
