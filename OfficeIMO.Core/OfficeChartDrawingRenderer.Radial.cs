namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private static bool HasRenderableOutsideRadialLabel(OfficeChartLayout layout,
        IReadOnlyList<string> categories, IReadOnlyList<(OfficeSeries Series, int SourceIndex)> series) {
        if (!layout.ShowDataLabels || layout.DataLabelPosition != OfficeChartDataLabelPosition.OutsideEnd)
            return false;
        for (int seriesIndex = 0; seriesIndex < series.Count; seriesIndex++) {
            (OfficeSeries values, int sourceIndex) = series[seriesIndex];
            for (int point = 0; point < categories.Count; point++) {
                if (!ShouldShowDataLabel(layout, sourceIndex, point) ||
                    !TryGetSeriesValue(values, point, out double value) ||
                    (seriesIndex > 0 && value <= 0D))
                    continue;
                if (layout.ShowDataLabelValues || layout.ShowDataLabelPercentages ||
                    layout.ShowDataLabelCategoryNames && !string.IsNullOrWhiteSpace(categories[point]) ||
                    layout.ShowDataLabelSeriesNames && !string.IsNullOrWhiteSpace(values.Name))
                    return true;
            }
        }
        return false;
    }

    private static void GetRadialPlotGeometry(double width, double height, double topBand,
        double bottomBand, double sideBand, bool leftLegend, double horizontalPadding,
        double verticalPadding, out double centerX, out double centerY, out double radius,
        out double visualWidth, out double contentHeight) {
        // Legend and title bands must leave a plot inside the authored frame, even on tiny exports.
        sideBand = Math.Max(0D, Math.Min(sideBand, width - Math.Min(1D, width)));
        topBand = Math.Max(0D, Math.Min(topBand, height - Math.Min(1D, height)));
        bottomBand = Math.Max(0D, Math.Min(bottomBand, height - topBand - Math.Min(1D, height)));
        visualWidth = width - sideBand;
        contentHeight = height - topBand - bottomBand;
        centerX = (leftLegend ? sideBand : 0D) + visualWidth / 2D;
        centerY = topBand + contentHeight / 2D;
        double preferredRadius = Math.Max(28D,
            Math.Min(visualWidth - horizontalPadding, contentHeight - verticalPadding) / 2D);
        radius = Math.Min(preferredRadius, Math.Min(visualWidth, contentHeight) / 2D);
    }

    private static void AddPieSeries(OfficeDrawing drawing, OfficeChartSnapshot snapshot, double width, double height, double contentTop, double bottomLegendHeight, bool doughnut, OfficeChartStyle style, OfficeChartLayout layout) {
        IReadOnlyList<string> categories = snapshot.Data.Categories;
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        if (categories.Count == 0 || series.Count == 0) {
            return;
        }

        if (doughnut) {
            AddDoughnutSeries(drawing, snapshot, width, height, contentTop, bottomLegendHeight, style, layout);
            return;
        }

        OfficeSeries values = series[0];
        double total = GetPositiveSeriesNormalizedTotal(values, categories.Count, out double scale);

        if (total <= 0D) {
            return;
        }

        double topCategoryLegendHeight = layout.LegendPosition == OfficeChartLegendPosition.Top
            ? GetCategoryLegendBandHeight(categories, width - 16D, layout)
            : 0D;
        IReadOnlyList<OfficeColor?> categoryPointColors = GetCategoryPointColors(style, values, categories.Count);
        if (topCategoryLegendHeight > 0D) {
            if (layout.LegendLayout == null) AddCategoryLegendBand(drawing, categories, 8D, contentTop + 2D, Math.Max(1D, width - 16D), style, layout, categoryPointColors, values.PointStyles);
            contentTop += topCategoryLegendHeight;
        }

        double categoryBottomLegendHeight = layout.LegendPosition == OfficeChartLegendPosition.Bottom
            ? GetCategoryLegendBandHeight(categories, width - 16D, layout)
            : bottomLegendHeight;
        double legendWidth = GetCategoryLegendWidth(categories, width, layout);
        bool leftLegend = layout.LegendPosition == OfficeChartLegendPosition.Left;
        bool outsideLabels = HasRenderableOutsideRadialLabel(layout, categories,
            new[] { (values, 0) });
        GetRadialPlotGeometry(width, height, contentTop, categoryBottomLegendHeight, legendWidth,
            leftLegend, outsideLabels ? 180D : 48D, outsideLabels ? 56D : 36D,
            out double centerX, out double centerY, out double radius,
            out double visualWidth, out double contentHeight);
        double labelLeftBound = leftLegend ? legendWidth : 0D;
        double labelRightBound = leftLegend ? width : width - legendWidth;
        if (PlaceRadialPlotArea(layout, width, height, 0D, 0D, ref centerX, ref centerY, ref radius)) {
            if (outsideLabels) RequireOutsideRadialLabelGutters(centerX, radius, labelLeftBound, labelRightBound);
        } else if (outsideLabels) {
            radius = ReserveOutsideRadialLabelGutters(radius, visualWidth);
        }
        int maximumExplosion = GetMaximumRenderableExplosion(values, categories.Count);
        radius /= 1D + maximumExplosion / 100D;
        // Best-fit labels stay inside their slices and move outside, with leader lines, when they do not fit. An
        // automatic plot area then shrinks to leave room for them; a manually placed one keeps its size. A pie too
        // small for outside labels keeps them inside, as before, and reports it.
        HashSet<int> movedOutside = FindBestFitLabelsOutsideSlices(snapshot, layout, values, total, scale, radius);
        if (movedOutside.Count > 0 && !outsideLabels && layout.PlotAreaLayout == null) {
            GetRadialPlotGeometry(width, height, contentTop, categoryBottomLegendHeight, legendWidth,
                leftLegend, 180D, 56D, out double wideCenterX, out double wideCenterY, out double wideRadius,
                out double wideVisualWidth, out double wideContentHeight);
            if (HasOutsideRadialLabelGutters(wideVisualWidth)) {
                (centerX, centerY, visualWidth, contentHeight) = (wideCenterX, wideCenterY, wideVisualWidth, wideContentHeight);
                radius = ReserveOutsideRadialLabelGutters(wideRadius, wideVisualWidth) / (1D + maximumExplosion / 100D);
                movedOutside = FindBestFitLabelsOutsideSlices(snapshot, layout, values, total, scale, radius);
            } else {
                movedOutside.Clear();
                ReportRenderApproximation(snapshot.Name,
                    "Best-fit data labels that do not fit inside their slices stay inside a pie too small for outside labels.");
            }
        }
        var outside = new List<RadialOutsideLabel>();
        double start = GetFirstSliceAngle(snapshot.RadialLayout);
        int zeroLabelIndex = 0;
        OfficeColor zeroLabelColor = GetPointDataLabelColor(style, values,
            Enumerable.Range(0, categories.Count).First(index => TryGetSeriesValue(values, index, out double firstValue) && firstValue > 0));
        for (int i = 0; i < categories.Count; i++) {
            if (!TryGetSeriesValue(values, i, out double seriesValue)) {
                continue;
            }

            double value = Math.Max(0D, seriesValue);
            double ratio = value / scale / total;
            double sweep = ratio * Math.PI * 2D;
            if (value > 0D) {
                double end = start + sweep;
                double middle = start + sweep / 2D;
                int explosion = values.PointExplosions?[i] ?? 0;
                double sliceCenterX = centerX + Math.Cos(middle) * radius * explosion / 100D;
                double sliceCenterY = centerY + Math.Sin(middle) * radius * explosion / 100D;
                var points = new List<OfficePoint> {
                    new OfficePoint(sliceCenterX, sliceCenterY)
                };
                int segments = GetRadialArcSegmentCount(radius, sweep);
                for (int segment = 0; segment <= segments; segment++) {
                    double angle = start + sweep * segment / segments;
                    points.Add(new OfficePoint(
                        sliceCenterX + Math.Cos(angle) * radius,
                        sliceCenterY + Math.Sin(angle) * radius));
                }

                OfficeColor sliceColor = GetPointColor(style, values, i);
                AddStyledPointPolygon(drawing, points, sliceColor, GetPointStyle(values, i), OfficeColor.White, 0.5D);
                if (ShouldShowDataLabel(layout, 0, i)) {
                    if (outsideLabels || movedOutside.Contains(i)) QueueRadialOutsideLabel(outside, layout, style, categories[i], values,
                        value, total, sliceCenterX, sliceCenterY, radius, middle, hasSlice: true,
                        percentageRatio: ratio);
                    else AddPieDataLabel(drawing, layout, style, GetPointDataLabelColor(style, values, i), categories[i], values, value, total, sliceCenterX, sliceCenterY, radius * PieInsideLabelRadiusRatio, middle, zeroLabelIndex: null, percentageRatio: ratio);
                }

                start = end;
            } else if (ShouldShowDataLabel(layout, 0, i)) {
                if (outsideLabels) QueueRadialOutsideLabel(outside, layout, style, categories[i], values,
                    0D, total, centerX, centerY, radius, GetFirstSliceAngle(snapshot.RadialLayout), hasSlice: false,
                    percentageRatio: 0D);
                else AddPieDataLabel(drawing, layout, style, zeroLabelColor, categories[i], values, 0D, total, centerX, centerY, radius * 0.9D, GetFirstSliceAngle(snapshot.RadialLayout), zeroLabelIndex, percentageRatio: 0D);
                zeroLabelIndex++;
            }
        }
        if (outside.Count > 0) AddRadialOutsideLabels(drawing, outside, layout, style,
            labelLeftBound, labelRightBound, contentTop, height - categoryBottomLegendHeight, centerX,
            radius * (1D + maximumExplosion / 100D));

        if (layout.LegendLayout is OfficeChartManualLayout legendLayout) {
            AddPlacedCategoryLegend(drawing, categories, legendLayout, width, height, contentTop - topCategoryLegendHeight,
                topCategoryLegendHeight, categoryBottomLegendHeight, legendWidth, contentTop + 12D, Math.Max(20D, contentHeight - 24D),
                style, layout, categoryPointColors, values.PointStyles);
        } else if (layout.OverlayLegend) {
            AddOverlayCategoryLegend(drawing, categories, leftLegend ? legendWidth : 0D, contentTop + 4D, visualWidth, Math.Max(20D, contentHeight - 8D), style, layout, categoryPointColors, values.PointStyles);
        } else {
            AddCategoryLegend(
                drawing,
                categories,
                leftLegend ? 6D : width - legendWidth + 6D,
                contentTop + 12D,
                Math.Max(0D, legendWidth - 12D),
                Math.Max(20D, contentHeight - 24D),
                style,
                layout,
                categoryPointColors, values.PointStyles);
        }

        if (!layout.OverlayLegend && categoryBottomLegendHeight > 0D && layout.LegendLayout == null) {
            AddCategoryLegendBand(drawing, categories, 8D, height - categoryBottomLegendHeight + 2D, Math.Max(1D, width - 16D), style, layout, categoryPointColors, values.PointStyles);
        }
    }

    private static void AddDoughnutSeries(OfficeDrawing drawing, OfficeChartSnapshot snapshot, double width, double height, double contentTop, double bottomLegendHeight, OfficeChartStyle style, OfficeChartLayout layout) {
        IReadOnlyList<string> categories = snapshot.Data.Categories;
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        var renderableSeries = new List<(OfficeSeries Series, int SourceIndex)>();
        for (int s = 0; s < series.Count; s++) {
            if (GetPositiveSeriesNormalizedTotal(series[s], categories.Count, out _) > 0D) {
                renderableSeries.Add((series[s], s));
            }
        }

        if (renderableSeries.Count == 0) {
            return;
        }

        double topCategoryLegendHeight = layout.LegendPosition == OfficeChartLegendPosition.Top
            ? GetCategoryLegendBandHeight(categories, width - 16D, layout)
            : 0D;
        OfficeSeries? legendSeries = GetCategoryLegendSeries(renderableSeries.ConvertAll(item => item.Series));
        IReadOnlyList<OfficeColor?>? legendPointColors = legendSeries == null ? null : GetCategoryPointColors(style, legendSeries, categories.Count);
        IReadOnlyList<OfficeChartPointStyle?>? legendPointStyles = legendSeries?.PointStyles;
        if (topCategoryLegendHeight > 0D) {
            if (layout.LegendLayout == null) AddCategoryLegendBand(drawing, categories, 8D, contentTop + 2D, Math.Max(1D, width - 16D), style, layout, legendPointColors, legendPointStyles);
            contentTop += topCategoryLegendHeight;
        }

        double categoryBottomLegendHeight = layout.LegendPosition == OfficeChartLegendPosition.Bottom
            ? GetCategoryLegendBandHeight(categories, width - 16D, layout)
            : bottomLegendHeight;
        double legendWidth = GetCategoryLegendWidth(categories, width, layout);
        bool leftLegend = layout.LegendPosition == OfficeChartLegendPosition.Left;
        bool outsideLabels = HasRenderableOutsideRadialLabel(layout, categories, renderableSeries);
        if (outsideLabels && layout.ShowDataLabelLeaderLines && renderableSeries.Count > 1 &&
            renderableSeries.Take(renderableSeries.Count - 1).Any(item =>
                Enumerable.Range(0, categories.Count).Any(index =>
                    TryGetSeriesValue(item.Series, index, out double value) && value > 0D &&
                    ShouldShowDataLabel(layout, item.SourceIndex, index) &&
                    (layout.ShowDataLabelValues || layout.ShowDataLabelPercentages ||
                     layout.ShowDataLabelCategoryNames && !string.IsNullOrWhiteSpace(categories[index]) ||
                     layout.ShowDataLabelSeriesNames && !string.IsNullOrWhiteSpace(item.Series.Name)))))
            throw new NotSupportedException("Outside leader lines cannot cross the outer ring of a multi-series doughnut.");
        GetRadialPlotGeometry(width, height, contentTop, categoryBottomLegendHeight, legendWidth,
            leftLegend, outsideLabels ? 180D : 48D, outsideLabels ? 56D : 36D,
            out double centerX, out double centerY, out double radius,
            out double visualWidth, out double contentHeight);
        double labelLeftBound = leftLegend ? legendWidth : 0D;
        double labelRightBound = leftLegend ? width : width - legendWidth;
        if (PlaceRadialPlotArea(layout, width, height, 0D, 0D, ref centerX, ref centerY, ref radius)) {
            if (outsideLabels) RequireOutsideRadialLabelGutters(centerX, radius, labelLeftBound, labelRightBound);
        } else if (outsideLabels) {
            radius = ReserveOutsideRadialLabelGutters(radius, visualWidth);
        }

        int maximumExplosion = renderableSeries.Max(item =>
            GetMaximumRenderableExplosion(item.Series, categories.Count));
        radius /= 1D + maximumExplosion / 100D;
        var outside = new List<RadialOutsideLabel>();
        double holeRadius = radius * snapshot.RadialLayout.DoughnutHolePercent / 100D;
        double ringThickness = (radius - holeRadius) / renderableSeries.Count;
        for (int s = 0; s < renderableSeries.Count; s++) {
            OfficeSeries values = renderableSeries[s].Series;
            int sourceSeriesIndex = renderableSeries[s].SourceIndex;
            double outerRadius = holeRadius + (s + 1) * ringThickness;
            double innerRadius = holeRadius + s * ringThickness;
            double total = GetPositiveSeriesNormalizedTotal(values, categories.Count, out double scale);
            double start = GetFirstSliceAngle(snapshot.RadialLayout);
            int zeroLabelIndex = 0;
            OfficeColor zeroLabelColor = GetPointDataLabelColor(style, values,
                Enumerable.Range(0, categories.Count).First(index => TryGetSeriesValue(values, index, out double firstValue) && firstValue > 0));
            for (int i = 0; i < categories.Count; i++) {
                if (!TryGetSeriesValue(values, i, out double seriesValue)) {
                    continue;
                }

                double value = Math.Max(0D, seriesValue);
                double ratio = value / scale / total;
                double sweep = ratio * Math.PI * 2D;
                if (value > 0D) {
                    double end = start + sweep;
                    double middle = start + sweep / 2D;
                    int explosion = values.PointExplosions?[i] ?? 0;
                    double sliceCenterX = centerX + Math.Cos(middle) * outerRadius * explosion / 100D;
                    double sliceCenterY = centerY + Math.Sin(middle) * outerRadius * explosion / 100D;
                    OfficeColor sliceColor = GetPointColor(style, values, i);
                    AddDoughnutSlice(drawing, sliceCenterX, sliceCenterY, outerRadius, innerRadius, start, sweep, sliceColor, GetPointStyle(values, i));
                    if (ShouldShowDataLabel(layout, sourceSeriesIndex, i)) {
                        if (outsideLabels) QueueRadialOutsideLabel(outside, layout, style, categories[i], values,
                            value, total, sliceCenterX, sliceCenterY, outerRadius, middle, hasSlice: true,
                            percentageRatio: ratio);
                        else AddPieDataLabel(drawing, layout, style, GetPointDataLabelColor(style, values, i), categories[i], values, value, total, sliceCenterX, sliceCenterY, (innerRadius + outerRadius) / 2D, middle, zeroLabelIndex: null, percentageRatio: ratio);
                    }

                    start = end;
                } else if (s == 0 && ShouldShowDataLabel(layout, sourceSeriesIndex, i)) {
                    if (outsideLabels) QueueRadialOutsideLabel(outside, layout, style, categories[i], values,
                        0D, total, centerX, centerY, outerRadius, GetFirstSliceAngle(snapshot.RadialLayout), hasSlice: false,
                        percentageRatio: 0D);
                    else AddPieDataLabel(drawing, layout, style, zeroLabelColor, categories[i], values, 0D, total, centerX, centerY, (innerRadius + outerRadius) / 2D, GetFirstSliceAngle(snapshot.RadialLayout), zeroLabelIndex, percentageRatio: 0D);
                    zeroLabelIndex++;
                }
            }
        }
        if (outsideLabels) AddRadialOutsideLabels(drawing, outside, layout, style,
            labelLeftBound, labelRightBound, contentTop, height - categoryBottomLegendHeight, centerX,
            radius * (1D + maximumExplosion / 100D));

        if (layout.LegendLayout is OfficeChartManualLayout legendLayout) {
            AddPlacedCategoryLegend(drawing, categories, legendLayout, width, height, contentTop - topCategoryLegendHeight,
                topCategoryLegendHeight, categoryBottomLegendHeight, legendWidth, contentTop + 12D, Math.Max(20D, contentHeight - 24D),
                style, layout, legendPointColors, legendPointStyles);
        } else if (layout.OverlayLegend) {
            AddOverlayCategoryLegend(drawing, categories, leftLegend ? legendWidth : 0D, contentTop + 4D, visualWidth, Math.Max(20D, contentHeight - 8D), style, layout, legendPointColors, legendPointStyles);
        } else {
            AddCategoryLegend(
                drawing,
                categories,
                leftLegend ? 6D : width - legendWidth + 6D,
                contentTop + 12D,
                Math.Max(0D, legendWidth - 12D),
                Math.Max(20D, contentHeight - 24D),
                style,
                layout,
                legendPointColors, legendPointStyles);
        }

        if (!layout.OverlayLegend && categoryBottomLegendHeight > 0D && layout.LegendLayout == null) {
            AddCategoryLegendBand(drawing, categories, 8D, height - categoryBottomLegendHeight + 2D, Math.Max(1D, width - 16D), style, layout, legendPointColors, legendPointStyles);
        }
    }

    private const double PieInsideLabelRadiusRatio = 0.58D;

    /// <summary>
    /// Finds the best-fit pie labels that do not fit inside their slice: every corner of the label box, centred at the
    /// inside-label radius on the slice's middle angle, must lie within the slice's angle and inside the circle.
    /// </summary>
    internal static HashSet<int> FindBestFitLabelsOutsideSlices(OfficeChartSnapshot snapshot, OfficeChartLayout layout,
        OfficeSeries values, double total, double scale, double radius) {
        var outside = new HashSet<int>();
        if (!layout.ShowDataLabels || layout.DataLabelPosition != OfficeChartDataLabelPosition.BestFit) return outside;
        IReadOnlyList<string> categories = snapshot.Data.Categories;
        double insideRadius = radius * PieInsideLabelRadiusRatio;
        // Slices are laid out from the same start angle and in the same order as they are drawn.
        double start = GetFirstSliceAngle(snapshot.RadialLayout);
        for (int i = 0; i < categories.Count; i++) {
            if (!TryGetSeriesValue(values, i, out double seriesValue)) continue;
            double ratio = Math.Max(0D, seriesValue) / scale / total;
            double sweep = ratio * Math.PI * 2D;
            double sliceStart = start;
            start += sweep;
            if (!ShouldShowDataLabel(layout, 0, i) || seriesValue <= 0D) continue;
            string label = FormatDataLabel(layout, categories[i], values, seriesValue, total, ratio);
            if (string.IsNullOrWhiteSpace(label)) continue;
            double halfWidth = GetPieInsideLabelWidth(label, layout) / 2D;
            double halfHeight = Math.Max(12D, layout.DataLabelFontSize + 6D) / 2D;
            double middle = sliceStart + sweep / 2D;
            double centerX = Math.Cos(middle) * insideRadius, centerY = Math.Sin(middle) * insideRadius;
            bool fits = true;
            foreach ((double cornerX, double cornerY) in new[] {
                         (centerX - halfWidth, centerY - halfHeight), (centerX + halfWidth, centerY - halfHeight),
                         (centerX - halfWidth, centerY + halfHeight), (centerX + halfWidth, centerY + halfHeight) }) {
                if (cornerX * cornerX + cornerY * cornerY > radius * radius) fits = false;
                // A slice that is the whole pie has no edges to cross.
                else if (sweep < Math.PI * 2D) {
                    double offset = Math.Atan2(cornerY, cornerX) - sliceStart;
                    offset -= Math.Floor(offset / (Math.PI * 2D)) * Math.PI * 2D;
                    if (offset > sweep) fits = false;
                }
                if (!fits) break;
            }
            if (!fits) outside.Add(i);
        }
        return outside;
    }

    private static double GetPieInsideLabelWidth(string label, OfficeChartLayout layout) =>
        Math.Min(78D, Math.Max(40D, label.Length * layout.DataLabelFontSize * 0.52D + 12D));

    private static void AddPieDataLabel(
        OfficeDrawing drawing,
        OfficeChartLayout layout,
        OfficeChartStyle style,
        OfficeColor labelColor,
        string category,
        OfficeSeries series,
        double value,
        double total,
        double centerX,
        double centerY,
        double radius,
        double angle,
        int? zeroLabelIndex, double percentageRatio) {
        string label = FormatDataLabel(layout, category, series, value, total, percentageRatio);
        if (string.IsNullOrWhiteSpace(label)) {
            return;
        }

        double labelWidth = GetPieInsideLabelWidth(label, layout);
        double labelHeight = Math.Max(12D, layout.DataLabelFontSize + 6D);
        double distance = radius;
        double x = centerX + Math.Cos(angle) * distance - labelWidth / 2D;
        double y = centerY + Math.Sin(angle) * distance - labelHeight / 2D;
        if (zeroLabelIndex.HasValue) {
            y += zeroLabelIndex.Value * (labelHeight + 1D);
        }

        AddDataLabel(drawing, layout, style, label, x, y, labelWidth, labelHeight, OfficeTextAlignment.Center, labelColor);
    }

    private static double GetFirstSliceAngle(OfficeChartRadialLayout layout) =>
        (layout.FirstSliceAngleDegrees - 90D) * Math.PI / 180D;

    private static OfficeColor GetReadableDataLabelColor(OfficeColor fillColor) {
        double srgbR = fillColor.R / 255D;
        double srgbG = fillColor.G / 255D;
        double srgbB = fillColor.B / 255D;
        double luminance = 0.2126D * srgbR + 0.7152D * srgbG + 0.0722D * srgbB;
        return luminance < 0.52D ? OfficeColor.White : OfficeColor.Black;
    }

    private static double GetPositiveSeriesNormalizedTotal(OfficeSeries values, int categoryCount,
        out double scale) {
        scale = 0D;
        for (int i = 0; i < categoryCount; i++)
            if (TryGetSeriesValue(values, i, out double value) && value > scale)
                scale = value;
        if (scale == 0D) return 0D;

        double total = 0D;
        for (int i = 0; i < categoryCount; i++) {
            if (TryGetSeriesValue(values, i, out double value) && value > 0D) {
                total += value / scale;
            }
        }

        return total;
    }

    private static int GetMaximumRenderableExplosion(OfficeSeries series, int categoryCount) {
        if (series.PointExplosions == null) return 0;
        int maximum = 0;
        for (int index = 0; index < categoryCount; index++)
            if (TryGetSeriesValue(series, index, out double value) && value > 0D)
                maximum = Math.Max(maximum, series.PointExplosions[index]);
        return maximum;
    }

    // Largest distance, in points, between a slice edge chord and the true arc. Below a
    // fiftieth of a point the straight segments cannot be seen on screen or in print.
    private const double RadialArcChordTolerance = 0.02D;
    private const int MaximumRadialArcSegments = 2048;

    /// <summary>
    /// Number of straight segments that keep a polygonal arc within <see cref="RadialArcChordTolerance"/>
    /// of the circle, so large pie and doughnut slices keep a smooth edge.
    /// </summary>
    internal static int GetRadialArcSegmentCount(double radius, double sweep) {
        if (!(radius > RadialArcChordTolerance) || !(sweep > 0D) || double.IsInfinity(radius) || double.IsInfinity(sweep)) return 4;
        double maximumStep = 2D * Math.Acos(1D - RadialArcChordTolerance / radius);
        // A multiple of four keeps vertices on the axis extremes of a full ring, as the
        // earlier 36-segment circle did, so the shape bounds match the circle.
        double segments = Math.Ceiling(Math.Ceiling(sweep / maximumStep) / 4D) * 4D;
        return (int)Math.Max(4D, Math.Min(MaximumRadialArcSegments, segments));
    }

    private static void AddPieSlice(OfficeDrawing drawing, double centerX, double centerY, double radius, double start, double sweep, OfficeColor color, OfficeChartPointStyle? pointStyle = null) {
        var points = new List<OfficePoint> {
            new OfficePoint(centerX, centerY)
        };
        int segments = GetRadialArcSegmentCount(radius, sweep);
        for (int segment = 0; segment <= segments; segment++) {
            double angle = start + sweep * segment / segments;
            points.Add(new OfficePoint(
                centerX + Math.Cos(angle) * radius,
                centerY + Math.Sin(angle) * radius));
        }

        AddStyledPointPolygon(drawing, points, color, pointStyle, OfficeColor.White, 0.5D);
    }

    private static void AddDoughnutSlice(OfficeDrawing drawing, double centerX, double centerY, double outerRadius, double innerRadius, double start, double sweep, OfficeColor color, OfficeChartPointStyle? pointStyle = null) {
        if (innerRadius <= 0D) {
            AddPieSlice(drawing, centerX, centerY, outerRadius, start, sweep, color, pointStyle);
            return;
        }

        int segments = GetRadialArcSegmentCount(outerRadius, sweep);
        var points = new List<OfficePoint>((segments + 1) * 2);
        for (int segment = 0; segment <= segments; segment++) {
            double angle = start + sweep * segment / segments;
            points.Add(new OfficePoint(
                centerX + Math.Cos(angle) * outerRadius,
                centerY + Math.Sin(angle) * outerRadius));
        }

        for (int segment = segments; segment >= 0; segment--) {
            double angle = start + sweep * segment / segments;
            points.Add(new OfficePoint(
                centerX + Math.Cos(angle) * innerRadius,
                centerY + Math.Sin(angle) * innerRadius));
        }

        AddStyledPointPolygon(drawing, points, color, pointStyle, OfficeColor.White, 0.5D);
    }

}
