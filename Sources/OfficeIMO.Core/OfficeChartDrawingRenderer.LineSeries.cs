namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private static void AddLineSeries(OfficeDrawing drawing, OfficeChartSnapshot snapshot, double plotLeft,
        double plotTop, double plotWidth, double plotHeight, OfficeChartStyle style, OfficeChartLayout layout,
        ValueRange? sharedValueAxisRange = null, OfficeChartAxisGroup? axisGroup = null, int? onlySeries = null) {
        IReadOnlyList<string> categories = snapshot.Data.Categories;
        List<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)> lineSeries = GetRenderableLineSeries(snapshot);
        if (axisGroup.HasValue) lineSeries = lineSeries.Where(item =>
            item.Series.AxisGroup == axisGroup.Value).ToList();
        if (onlySeries.HasValue) lineSeries = lineSeries.Where(item => item.SourceIndex == onlySeries.Value).ToList();
        if (categories.Count == 0 || lineSeries.Count == 0) {
            return;
        }

        ValueRange range = sharedValueAxisRange ?? ApplyValueAxisScale(GetLineSeriesRenderRange(snapshot, lineSeries, categories.Count, layout), layout, horizontal: false);
        if (layout.PlotDetails?.LineGroups is not { } groups) {
            AddLineGroup(drawing, snapshot, lineSeries, plotLeft, plotTop, plotWidth, plotHeight, style, layout, range, axisGroup, layout.PlotDetails?.ForAxisGroup(axisGroup));
            return;
        }
        // Every group draws its own lines, then its bars, below the next group.
        foreach (var group in lineSeries.GroupBy(item => item.Series.LineDetails?.LineGroup).OrderBy(group => group.Key))
            AddLineGroup(drawing, snapshot, group.ToList(), plotLeft, plotTop, plotWidth, plotHeight, style, layout, range, axisGroup,
                group.Key is int key && groups.TryGetValue(key, out OfficeChartPlotDetails? found) ? found : null);
    }

    private static void AddLineGroup(OfficeDrawing drawing, OfficeChartSnapshot snapshot, List<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)> lineSeries,
        double plotLeft, double plotTop, double plotWidth, double plotHeight, OfficeChartStyle style, OfficeChartLayout layout,
        ValueRange range, OfficeChartAxisGroup? axisGroup, OfficeChartPlotDetails? details) {
        IReadOnlyList<string> categories = snapshot.Data.Categories;
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        bool clipPlot = HasExplicitValueBounds(layout, axisGroup, IsBarChart(snapshot.ChartType));
        var plotBounds = new ChartPlotBounds(plotLeft, plotTop, plotWidth, plotHeight);
        int first = drawing.Elements.Count;
        OfficeDrawing geometry = clipPlot ? new OfficeDrawing(drawing.Width, drawing.Height) : drawing;
        OfficeDrawing labels = clipPlot ? new OfficeDrawing(drawing.Width, drawing.Height) : drawing;
        // Drop lines go under the lines and up/down bars over them, but their ends are only known once all lines are stacked.
        bool decorated = details?.LineDropLines != null || details?.UpDownBars != null;
        OfficeDrawing plot = geometry;
        if (decorated) {
            geometry = new OfficeDrawing(drawing.Width, drawing.Height);
            if (!clipPlot) labels = new OfficeDrawing(drawing.Width, drawing.Height);
        }
        CategoryValues? plottedValues = decorated ? new CategoryValues(categories.Count) : null;
        if (layout.ShowHighLowLines && details?.HighLowLines != false) {
            AddHighLowLines(plot, snapshot, lineSeries, plotLeft, plotTop, plotWidth, plotHeight, range, style, layout);
        }
        var positiveCumulativeByKind = new Dictionary<OfficeChartType, double[]>();
        var negativeCumulativeByKind = new Dictionary<OfficeChartType, double[]>();
        var stackedSeriesByKind = lineSeries
            .Where(item => IsStackedLineChart(item.Kind) || IsPercentStackedLineChart(item.Kind))
            .GroupBy(item => item.Kind)
            .ToDictionary(group => group.Key, group => group.Select(item => item.Series).ToList());
        var percentStackedTotalsByKind = stackedSeriesByKind
            .Where(group => IsPercentStackedLineChart(group.Key))
            .ToDictionary(group => group.Key, group => BuildPercentStackedTotals(group.Value, categories.Count));
        // Error bars sit above every line, so they are drawn once all lines are drawn.
        var errorBars = new List<Action>();
        foreach ((OfficeSeries currentSeries, int sourceSeriesIndex, OfficeChartType kind) in lineSeries) {
            bool currentStacked = IsStackedLineChart(kind) || IsPercentStackedLineChart(kind);
            bool currentPercentStacked = IsPercentStackedLineChart(kind);
            double[] positiveCumulative = currentStacked ? GetCumulative(positiveCumulativeByKind, kind, categories.Count) : Array.Empty<double>();
            double[] negativeCumulative = currentStacked ? GetCumulative(negativeCumulativeByKind, kind, categories.Count) : Array.Empty<double>();
            OfficeColor color = GetSeriesColor(style, series, sourceSeriesIndex);
            bool showMarkers = layout.ShowMarkers && currentSeries.ResolveMarkerVisibility(kind, OfficeTheme.Default);
            double strokeWidth = GetSeriesStrokeWidth(currentSeries, OfficeTheme.Default.ChartStyle.LineWidth.ToPoints());
            OfficeStrokeDashStyle dashStyle = GetSeriesStrokeDashStyle(currentSeries);
            var points = new OfficePoint[categories.Count];
            var plotted = new bool[categories.Count];
            for (int i = 0; i < categories.Count; i++) {
                if (!TryGetSeriesValue(currentSeries, i, out double value)) {
                    continue;
                }

                double rawValue = currentPercentStacked ? NormalizePercentStackedValue(percentStackedTotalsByKind[kind], i, value) : value;
                double baseline = currentStacked
                    ? currentSeries.StackBases?[i] ?? (rawValue >= 0D ? positiveCumulative[i] : negativeCumulative[i])
                    : 0D;
                double plottedValue = currentStacked ? baseline + rawValue : value;

                points[i] = new OfficePoint(GetCartesianCategoryPointX(snapshot, plotLeft, plotWidth, i, categories.Count, layout),
                    clipPlot ? plottedValue
                        : ToPlotY(plottedValue, range.Min, range.Max, plotTop, plotHeight));
                plotted[i] = true;
                if (!IsVisibleCategory(i, layout)) continue;
                plottedValues?.Add(i, plottedValue, sourceSeriesIndex == lineSeries[0].SourceIndex,
                    sourceSeriesIndex == lineSeries[lineSeries.Count - 1].SourceIndex);
                if (!currentPercentStacked && currentSeries.ErrorBars != null) {
                    OfficeSeries barSeries = currentSeries;
                    int point = i;
                    double barValue = value, offset = plottedValue - value, barX = points[i].X;
                    errorBars.Add(() => AddPointErrorBars(geometry, barSeries, point, barValue, offset, barX, horizontal: false,
                        item => ToPlotY(item, range.Min, range.Max, plotTop, plotHeight), range));
                }
            }

            if (currentSeries.ConnectLine && currentSeries.SeriesStyle?.ShowOutline != false) {
                OfficePoint[] outlinePoints = points;
                bool[] outlinePlotted = plotted;
                if (layout.PlotDetails?.DateSlots is { } dates) {
                    outlinePoints = Array.ConvertAll(dates.Order, index => points[index]);
                    outlinePlotted = Array.ConvertAll(dates.Order, index => plotted[index]);
                }
                if (layout.BlankDisplay == OfficeChartBlankDisplay.Span)
                    CompactPlottedPoints(outlinePoints, outlinePlotted, out outlinePoints, out outlinePlotted);
                OfficeStrokeLineJoin? lineJoin = currentSeries.SeriesStyle?.OutlineJoin;
                if (currentSeries.LineDetails?.Smooth == true) {
                    outlinePoints = CreateSmoothLine(outlinePoints, outlinePlotted, out List<bool> visible).ToArray();
                    outlinePlotted = visible.ToArray();
                    lineJoin = OfficeStrokeLineJoin.Round;
                }
                ClipToDateLimits(ref outlinePoints, ref outlinePlotted, plotLeft, plotWidth, layout, currentSeries.LineDetails?.Smooth == true);
                // One shadow follows the whole line.
                if (currentSeries.SeriesStyle?.Effects?.Shadow != null) lineJoin ??= OfficeStrokeLineJoin.Round;
                int lineStart = geometry.Elements.Count;
                if (currentSeries.LineDetails?.VariesByPoint == true) {
                    int[] order = (layout.PlotDetails?.DateSlots?.Order ?? Enumerable.Range(0, points.Length)).Where(index => plotted[index]).ToArray();
                    AddVaryingLine(currentSeries, color, outlinePoints, outlinePlotted, points, order, AddLine);
                } else AddLine(outlinePoints, outlinePlotted, currentSeries.SeriesStyle?.OutlineColor ?? color);
                AddSeriesShadow(geometry, lineStart, currentSeries.SeriesStyle);

                void AddLine(OfficePoint[] linePoints, bool[] linePlotted, OfficeColor lineColor) {
                    if (lineJoin is OfficeStrokeLineJoin join) {
                        AddJoinedSeriesOutline(geometry, linePoints, lineColor,
                            strokeWidth, dashStyle, join, linePlotted, plotBounds: clipPlot ? plotBounds : null,
                            valueRange: clipPlot ? range : null, cap: currentSeries.SeriesStyle?.OutlineCap);
                    } else {
                        for (int i = 1; i < linePoints.Length; i++) {
                            if (!linePlotted[i - 1] || !linePlotted[i]) {
                                continue;
                            }

                            OfficePoint start = linePoints[i - 1], end = linePoints[i];
                            if (clipPlot && !TryClipValueSegment(start, end, range, plotBounds, out start, out end)) continue;
                            double x1 = start.X;
                            double y1 = start.Y;
                            double x2 = end.X;
                            double y2 = end.Y;
                            if (x1 == x2 && y1 == y2) continue;
                            double minX = Math.Min(x1, x2);
                            double minY = Math.Min(y1, y2);
                            OfficeShape segment = OfficeShape.Line(x1 - minX, y1 - minY, x2 - minX, y2 - minY);
                            segment.StrokeLineCap = currentSeries.SeriesStyle?.OutlineCap;
                            AddShape(geometry, segment, minX, minY, null, lineColor, currentSeries.SeriesStyle?.OutlineWidth?.ToPoints() ?? strokeWidth, dashStyle);
                        }
                    }
                }
            }

            for (int i = 0; i < categories.Count; i++) {
                if (!plotted[i] || !IsVisibleCategory(i, layout)) {
                    continue;
                }

                if (clipPlot && (points[i].Y < range.Min || points[i].Y > range.Max)) continue;
                OfficePoint renderPoint = clipPlot
                    ? new OfficePoint(points[i].X, ToPlotY(points[i].Y, range.Min, range.Max, plotTop, plotHeight))
                    : points[i];

                if (showMarkers) {
                    OfficeColor pointColor = GetPointColor(currentSeries.PointColors, i, color);
                    AddMarker(geometry, WithPointMarker(currentSeries, i), renderPoint, 4D, pointColor, 1D, GetPointStyle(currentSeries.PointStyles, i));
                }

                double value = GetSeriesValue(currentSeries, i);
                if (IsOfficeChart(layout)) {
                    AddOfficePointLabel(labels, snapshot, layout, style, categories[i], currentSeries, GetPointColor(currentSeries.PointColors, i, color), renderPoint,
                        sourceSeriesIndex, i, OfficeChartType.Line, 4D);
                    continue;
                }
                AddPointDataLabel(
                    labels,
                    layout,
                    style,
                    categories[i],
                    currentSeries,
                    value,
                    GetDataLabelCategoryTotal(series, i),
                    renderPoint.X,
                    renderPoint.Y,
                    sourceSeriesIndex,
                    i);
            }

            if (currentStacked) {
                for (int i = 0; i < categories.Count; i++) {
                    if (!TryGetSeriesValue(currentSeries, i, out double seriesValue)) {
                        continue;
                    }

                    double value = currentPercentStacked ? NormalizePercentStackedValue(percentStackedTotalsByKind[kind], i, seriesValue) : seriesValue;
                    if (value >= 0D) {
                        positiveCumulative[i] += value;
                    } else {
                        negativeCumulative[i] += value;
                    }
                }
            }
        }
        foreach (Action draw in errorBars) draw();
        if (plottedValues != null) {
            if (details!.LineDropLines != null)
                AddDropLines(plot, snapshot, details.LineDropLines, plottedValues.Highest, plotLeft, plotTop, plotWidth, plotHeight, range, style, layout);
            plot.AddDrawing(geometry, 0D, 0D);
            if (details.UpDownBars != null && lineSeries.Count > 1)
                AddUpDownBars(plot, snapshot, details.UpDownBars, plottedValues, plotLeft, plotTop, plotWidth, plotHeight, range, layout,
                    axisGroup == OfficeChartAxisGroup.Secondary ? layout.SecondaryValueAxis?.IsReversed == true : layout.ReverseVerticalValueAxis);
            geometry = plot;
            if (!clipPlot) drawing.AddDrawing(labels, 0D, 0D);
        }
        if (clipPlot) AddClippedPlotGeometry(drawing, geometry, labels, plotBounds);
        // The shadows of a group fall on the groups drawn before it.
        else MoveShadowsBelow(drawing, first, plotBounds);
    }

}
