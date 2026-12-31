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
        IReadOnlyList<string> categories = FormatCategoryNames(snapshot, layout);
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
        OfficeChartSecondPlot? secondPlot = layout.PlotDetails?.SecondPlot;
        IReadOnlyList<int> movedPoints = secondPlot?.SelectPoints(values.Values.Take(categories.Count).ToArray()) ?? Array.Empty<int>();
        if (!movedPoints.Any(index => TryGetSeriesValue(values, index, out double movedValue) && movedValue > 0D)) secondPlot = null;
        bool office = IsOfficeChart(layout);
        bool outsideLabels = !office && HasRenderableOutsideRadialLabel(layout, categories,
            new[] { (values, 0) });
        bool wantsOutsideLabels = outsideLabels;
        PlaceRadialSlices(snapshot, layout, width, height, contentTop, categoryBottomLegendHeight, legendWidth, ref outsideLabels,
            out double centerX, out double centerY, out double radius, out double visualWidth, out double contentHeight);
        bool movedInside = wantsOutsideLabels && !outsideLabels;
        double labelLeftBound = leftLegend ? legendWidth : 0D;
        double labelRightBound = leftLegend ? width : width - legendWidth;
        int maximumExplosion = GetMaximumRenderableExplosion(values, categories.Count);
        if (maximumExplosion > 0 && secondPlot != null) {
            maximumExplosion = 0;
            ReportRenderApproximation(snapshot.Name, "The slices of a pie with a second plot are drawn together instead of pulled out.");
        }
        radius /= 1D + maximumExplosion / 100D;
        bool officeLabelsBeside = office && layout.PlotAreaLayout == null &&
            HasOfficeLabelsBesideSlices(layout, 0, categories.Count + (secondPlot != null ? 1 : 0));
        if (officeLabelsBeside && secondPlot == null) radius *= OfficeRadialLabelScale;
        var officeLabels = new List<OfficeSliceLabel>();
        // Best-fit labels stay inside their slices and move outside, with leader lines, when they do not fit. An
        // automatic plot area then shrinks to leave room for them; a manually placed one keeps its size. A pie too
        // small for outside labels keeps them inside, as before, and reports it.
        HashSet<int> movedOutside = secondPlot != null || office ? new HashSet<int>() : FindBestFitLabelsOutsideSlices(snapshot, layout, values, total, scale, radius);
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
        ThreeDPie? solidPie = null;
        PieTilt tilt = PieTilt.None;
        if (layout.PlotDetails?.ThreeD is { } view && secondPlot == null) {
            double share = officeLabelsBeside ? OfficeRadialLabelScale : 1D;
            double areaWidth = Math.Max(Math.Min(visualWidth, 20D), visualWidth - 2D * OfficeBubblePlotMargin), areaHeight = Math.Max(Math.Min(contentHeight, 20D), contentHeight - OfficeBubblePlotMargin - 7.5D);
            if (layout.PlotAreaLayout is OfficeChartManualLayout placed) {
                areaWidth = Math.Max(1D, placed.Resolve(horizontal: true, width, centerX - areaWidth / 2D, areaWidth).Item2);
                areaHeight = Math.Max(1D, placed.Resolve(horizontal: false, height, centerY - areaHeight / 2D, areaHeight).Item2);
            }
            solidPie = new ThreeDPie(drawing, view, centerX, centerY, areaWidth * share, areaHeight * share, maximumExplosion / 100D);
            (centerX, centerY) = (solidPie.Center.X, solidPie.Center.Y);
            radius = solidPie.Radius;
            tilt = solidPie.Tilt;
            start += view.Rotation * Math.PI / 180D;
        }
        // The slices of a pie with a height are drawn from the back to the front.
        var solidSlices = new List<(double Nearness, Action Draw)>();
        int zeroLabelIndex = 0;
        OfficeColor zeroLabelColor = GetPointDataLabelColor(style, values,
            Enumerable.Range(0, categories.Count).First(index => TryGetSeriesValue(values, index, out double firstValue) && firstValue > 0));
        int slicesStart = drawing.Elements.Count;
        if (secondPlot != null)
            AddPieWithSecondPlot(drawing, snapshot, secondPlot, movedPoints, values, total, scale, centerX, centerY, radius, visualWidth, officeLabelsBeside ? OfficeRadialLabelScale : 1D, style, layout);
        for (int i = 0; i < categories.Count && secondPlot == null; i++) {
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
                double sliceCenterY = centerY + Math.Sin(middle) * radius * tilt.Flatten * explosion / 100D;
                OfficeColor sliceColor = GetPointColor(style, values, i);
                if (solidPie != null) {
                    double sliceStart = start;
                    OfficeChartPointStyle? sliceStyle = GetPointStyle(values, i);
                    solidSlices.Add((Math.Sin(middle), () => solidPie.AddSlice(sliceStart, sweep, Math.Cos(middle) * explosion / 100D, Math.Sin(middle) * explosion / 100D, sliceColor, sliceStyle)));
                } else AddPieSlice(drawing, sliceCenterX, sliceCenterY, radius, start, sweep, sliceColor, GetPointStyle(values, i), separated: layout.PlotDetails == null);
                if (office) {
                    QueueOfficeSliceLabel(officeLabels, drawing, snapshot, layout, style, values, 0, i, categories[i], ratio, sliceCenterX, sliceCenterY, radius, 0D, start, sweep, tilt: tilt);
                } else if (ShouldShowDataLabel(layout, 0, i)) {
                    if (outsideLabels || movedOutside.Contains(i)) QueueRadialOutsideLabel(outside, layout, style, categories[i], values,
                        value, total, sliceCenterX, sliceCenterY, radius, middle, hasSlice: true,
                        percentageRatio: ratio, i);
                    else AddPieDataLabel(drawing, layout, style, GetPointDataLabelColor(style, values, i), categories[i], values, value, total, sliceCenterX, sliceCenterY, radius * PieInsideLabelRadiusRatio, middle, zeroLabelIndex: null, percentageRatio: ratio, i,
                        movedInside ? (snapshot.Name, GetSliceLabelRoom(style, layout, radius * PieInsideLabelRadiusRatio, radius, 0D, start, sweep)) : null);
                }

                start = end;
            } else if (office) {
                QueueOfficeSliceLabel(officeLabels, drawing, snapshot, layout, style, values, 0, i, categories[i], 0D, centerX, centerY, radius, 0D, start, 0D, tilt: tilt);
            } else if (ShouldShowDataLabel(layout, 0, i)) {
                if (outsideLabels) QueueRadialOutsideLabel(outside, layout, style, categories[i], values,
                    0D, total, centerX, centerY, radius, GetFirstSliceAngle(snapshot.RadialLayout), hasSlice: false,
                    percentageRatio: 0D, i);
                else AddPieDataLabel(drawing, layout, style, zeroLabelColor, categories[i], values, 0D, total, centerX, centerY, radius * 0.9D, GetFirstSliceAngle(snapshot.RadialLayout), zeroLabelIndex, percentageRatio: 0D, i, movedInside ? (snapshot.Name, MaximumReservedRadialLabelWidth) : null);
                zeroLabelIndex++;
            }
        }
        foreach ((_, Action draw) in solidSlices.OrderBy(slice => slice.Nearness)) draw();
        MoveShadowsBelow(drawing, slicesStart);
        DrawOfficeSliceLabels(drawing, officeLabels);
        if (outside.Count > 0) AddRadialOutsideLabels(drawing, outside, layout, style, snapshot.Name,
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
        IReadOnlyList<string> categories = FormatCategoryNames(snapshot, layout);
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
        bool office = IsOfficeChart(layout);
        bool outsideLabels = !office && HasRenderableOutsideRadialLabel(layout, categories, renderableSeries);
        if (outsideLabels && layout.ShowDataLabelLeaderLines && renderableSeries.Count > 1 &&
            renderableSeries.Take(renderableSeries.Count - 1).Any(item =>
                Enumerable.Range(0, categories.Count).Any(index =>
                    TryGetSeriesValue(item.Series, index, out double value) && value > 0D &&
                    ShouldShowDataLabel(layout, item.SourceIndex, index) &&
                    (layout.ShowDataLabelValues || layout.ShowDataLabelPercentages ||
                     layout.ShowDataLabelCategoryNames && !string.IsNullOrWhiteSpace(categories[index]) ||
                     layout.ShowDataLabelSeriesNames && !string.IsNullOrWhiteSpace(item.Series.Name)))))
            throw new NotSupportedException("Outside leader lines cannot cross the outer ring of a multi-series doughnut.");
        bool wantsOutsideLabels = outsideLabels;
        PlaceRadialSlices(snapshot, layout, width, height, contentTop, categoryBottomLegendHeight, legendWidth, ref outsideLabels,
            out double centerX, out double centerY, out double radius, out double visualWidth, out double contentHeight);
        bool movedInside = wantsOutsideLabels && !outsideLabels;
        double labelLeftBound = leftLegend ? legendWidth : 0D;
        double labelRightBound = leftLegend ? width : width - legendWidth;

        int maximumExplosion = renderableSeries.Max(item =>
            GetMaximumRenderableExplosion(item.Series, categories.Count));
        radius /= 1D + maximumExplosion / 100D;
        // Labels stay inside their ring, but Office makes the same room for them as beside a pie.
        if (office && layout.PlotAreaLayout == null && renderableSeries.Any(item =>
                Enumerable.Range(0, categories.Count).Any(index => HasOfficeLabel(layout, item.SourceIndex, index))))
            radius *= OfficeRadialLabelScale;
        var officeLabels = new List<OfficeSliceLabel>();
        var outside = new List<RadialOutsideLabel>();
        double holeRadius = radius * snapshot.RadialLayout.DoughnutHolePercent / 100D;
        double ringThickness = (radius - holeRadius) / renderableSeries.Count;
        int slicesStart = drawing.Elements.Count;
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
                    AddDoughnutSlice(drawing, sliceCenterX, sliceCenterY, outerRadius, innerRadius, start, sweep, sliceColor, GetPointStyle(values, i), separated: layout.PlotDetails == null);
                    if (office) {
                        QueueOfficeSliceLabel(officeLabels, drawing, snapshot, layout, style, values, sourceSeriesIndex, i, categories[i], ratio,
                            sliceCenterX, sliceCenterY, outerRadius, innerRadius, start, sweep);
                    } else if (ShouldShowDataLabel(layout, sourceSeriesIndex, i)) {
                        if (outsideLabels) QueueRadialOutsideLabel(outside, layout, style, categories[i], values,
                            value, total, sliceCenterX, sliceCenterY, outerRadius, middle, hasSlice: true,
                            percentageRatio: ratio, i);
                        else AddPieDataLabel(drawing, layout, style, GetPointDataLabelColor(style, values, i), categories[i], values, value, total, sliceCenterX, sliceCenterY, (innerRadius + outerRadius) / 2D, middle, zeroLabelIndex: null, percentageRatio: ratio, i,
                            movedInside ? (snapshot.Name, GetSliceLabelRoom(style, layout, (innerRadius + outerRadius) / 2D, outerRadius, innerRadius, start, sweep)) : null);
                    }

                    start = end;
                } else if (office) {
                    QueueOfficeSliceLabel(officeLabels, drawing, snapshot, layout, style, values, sourceSeriesIndex, i, categories[i], 0D,
                        centerX, centerY, outerRadius, innerRadius, start, 0D);
                } else if (s == 0 && ShouldShowDataLabel(layout, sourceSeriesIndex, i)) {
                    if (outsideLabels) QueueRadialOutsideLabel(outside, layout, style, categories[i], values,
                        0D, total, centerX, centerY, outerRadius, GetFirstSliceAngle(snapshot.RadialLayout), hasSlice: false,
                        percentageRatio: 0D, i);
                    else AddPieDataLabel(drawing, layout, style, zeroLabelColor, categories[i], values, 0D, total, centerX, centerY, (innerRadius + outerRadius) / 2D, GetFirstSliceAngle(snapshot.RadialLayout), zeroLabelIndex, percentageRatio: 0D, i, movedInside ? (snapshot.Name, MaximumReservedRadialLabelWidth) : null);
                    zeroLabelIndex++;
                }
            }
        }
        MoveShadowsBelow(drawing, slicesStart);
        DrawOfficeSliceLabels(drawing, officeLabels);
        if (outsideLabels) AddRadialOutsideLabels(drawing, outside, layout, style, snapshot.Name,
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
        IReadOnlyList<string> categories = FormatCategoryNames(snapshot, layout);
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
            string label = FormatDataLabel(layout, categories[i], values, seriesValue, total, ratio, i);
            if (string.IsNullOrWhiteSpace(label)) continue;
            double halfWidth = GetPieInsideLabelWidth(label, layout) / 2D;
            double halfHeight = Math.Max(12D, layout.DataLabelFontSize.ToPoints() + 6D) / 2D;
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
        Math.Min(78D, Math.Max(40D, label.Length * layout.DataLabelFontSize.ToPoints() * 0.52D + 12D));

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
        int? zeroLabelIndex, double percentageRatio, int pointIndex, (string Source, double Room)? movedInside = null) {
        string label = FormatDataLabel(layout, category, series, value, total, percentageRatio, pointIndex);
        if (string.IsNullOrWhiteSpace(label)) {
            return;
        }

        double labelWidth = GetPieInsideLabelWidth(label, layout);
        // A label meant for outside the slices is left out rather than shortened when it needs more room than its slice has.
        if (movedInside is { } moved) {
            double textWidth = MeasureChartTextWidth(label, string.IsNullOrWhiteSpace(layout.DataLabelFontFamily) ? style.FontFamily : layout.DataLabelFontFamily,
                layout.DataLabelFontSize.ToPoints(), layout.DataLabelFontStyle ?? OfficeFontStyle.Regular);
            labelWidth = Math.Max(40D, textWidth + 12D);
            if ((HasVisibleDataLabelBox(style) ? labelWidth : textWidth) > moved.Room) {
                ReportRenderApproximation(moved.Source, "Data labels that do not fit inside the slices are left out.");
                return;
            }
        }
        double labelHeight = Math.Max(12D, layout.DataLabelFontSize.ToPoints() + 6D);
        double distance = radius;
        double x = centerX + Math.Cos(angle) * distance - labelWidth / 2D;
        double y = centerY + Math.Sin(angle) * distance - labelHeight / 2D;
        if (zeroLabelIndex.HasValue) {
            y += zeroLabelIndex.Value * (labelHeight + 1D);
        }

        AddDataLabel(drawing, layout, style, label, x, y, labelWidth, labelHeight, OfficeAlignment.Center, labelColor);
    }

    /// <summary>The widest label, with its box when that is visible, that stays in a slice when it is centred at the given radius on the middle of the slice.</summary>
    private static double GetSliceLabelRoom(OfficeChartStyle style, OfficeChartLayout layout, double labelRadius, double outerRadius, double innerRadius, double start, double sweep) {
        double middle = start + sweep / 2D;
        double x = Math.Cos(middle) * labelRadius, y = Math.Sin(middle) * labelRadius;
        double fontSize = layout.DataLabelFontSize.ToPoints();
        double halfHeight = HasVisibleDataLabelBox(style) ? Math.Max(12D, fontSize + 6D) / 2D : fontSize * 0.6D;
        double room = double.MaxValue;
        foreach (double edge in new[] { y - halfHeight, Math.Max(y - halfHeight, Math.Min(0D, y + halfHeight)), y + halfHeight }) {
            if (Math.Abs(edge) >= outerRadius) return 0D;
            room = Math.Min(room, Math.Sqrt(outerRadius * outerRadius - edge * edge) - Math.Abs(x));
            if (Math.Abs(edge) < innerRadius) room = Math.Min(room, Math.Abs(x) - Math.Sqrt(innerRadius * innerRadius - edge * edge));
        }
        if (sweep < Math.PI * 2D) {
            // The part of each straight side that runs at the height of the label.
            foreach (double side in new[] { start, start + sweep }) {
                double sin = Math.Sin(side), cos = Math.Cos(side), from = 0D, to = outerRadius;
                if (Math.Abs(sin) < 1E-9) {
                    if (Math.Abs(y) >= halfHeight) continue;
                } else {
                    double first = (y - halfHeight) / sin, second = (y + halfHeight) / sin;
                    from = Math.Max(from, Math.Min(first, second));
                    to = Math.Min(to, Math.Max(first, second));
                    if (from >= to) continue;
                }
                double near = from * cos - x, far = to * cos - x;
                room = Math.Min(room, near * far <= 0D ? 0D : Math.Min(Math.Abs(near), Math.Abs(far)));
            }
        }
        return Math.Max(0D, room * 2D);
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

    // Slice edges are cubic Bézier arcs, so they stay smooth at any zoom and in print.
    private static void AddPieSlice(OfficeDrawing drawing, double centerX, double centerY, double radius, double start, double sweep, OfficeColor color, OfficeChartPointStyle? pointStyle, bool separated) =>
        AddDoughnutSlice(drawing, centerX, centerY, radius, 0D, start, sweep, color, pointStyle, separated);

    /// <remarks>Office draws no white line between the slices of a chart read from a file unless one is stored.</remarks>
    private static void AddDoughnutSlice(OfficeDrawing drawing, double centerX, double centerY, double outerRadius, double innerRadius, double start, double sweep, OfficeColor color, OfficeChartPointStyle? pointStyle, bool separated) {
        if (!(outerRadius > 0D) || !(sweep > 0D)) return;
        AddStyledPointPath(drawing, OfficeGeometry.CreateCircularSectorPathCommands(centerX, centerY, outerRadius,
            innerRadius, start, sweep), color, pointStyle, separated ? OfficeColor.White : null, 0.5D, slice: innerRadius <= 0D && sweep < 2D * Math.PI);
    }

}
