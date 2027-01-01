using System.Globalization;

namespace OfficeIMO.Drawing;

/// <summary>
/// Renders dependency-free chart snapshots into vector drawing primitives shared by OfficeIMO exporters.
/// </summary>
public static partial class OfficeChartDrawingRenderer {
    private const double MinimumChartCanvasWidth = 240D;
    private const double MinimumChartCanvasHeight = 150D;

    /// <summary>
    /// Renders a chart snapshot into an <see cref="OfficeDrawing"/> scene.
    /// </summary>
    /// <param name="snapshot">Chart snapshot to render.</param>
    /// <param name="options">Optional style and layout overrides and canvas sizing. Null uses the snapshot's own
    /// style and layout on a canvas of at least 240 by 150 points.</param>
    /// <param name="cancellationToken">Token that cancels rendering.</param>
    /// <returns>Vector drawing containing the chart plot area and series marks. Run
    /// <see cref="OfficeDrawingQualityAnalyzer.Analyze(OfficeDrawing, OfficeDrawingQualityOptions?)"/> on it to check
    /// the rendered scene; image exports report what the renderer approximates as diagnostics.</returns>
    public static OfficeDrawing Render(OfficeChartSnapshot snapshot, OfficeChartRenderOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Render(snapshot, options, diagnostics: null, pointRendered: null, cancellationToken);

    /// <summary>Renders a chart and reports approximated appearance to the caller's diagnostic sink.</summary>
    internal static OfficeDrawing Render(OfficeChartSnapshot snapshot, OfficeChartRenderOptions? options,
        ICollection<OfficeDiagnostic>? diagnostics, Action<OfficeChartPointPlacement>? pointRendered = null,
        CancellationToken cancellationToken = default, Action<int>? bandsCounted = null) {
        ArgumentNullException.ThrowIfNull(snapshot);
        cancellationToken.ThrowIfCancellationRequested();
        bool flattened = options != null && LosesView(snapshot.Layout, options.Layout);
        if (options != null) {
            options.Validate();
            if (options.Style != null || options.Layout != null) {
                snapshot = snapshot with {
                    Style = options.Style ?? snapshot.Style,
                    Layout = options.Layout == null ? snapshot.Layout : KeepCalculation(snapshot.Layout, KeepWaterfall(snapshot.Layout, options.Layout))
                };
            }
        }
        // Office draws a small chart at its own size.
        bool useMinimumCanvas = options?.MinimumCanvas ?? !IsOfficeChart(snapshot.Layout);
        // A layout of the caller has no view.
        if (flattened) diagnostics?.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning, OfficeDiagnosticCodes.ChartFlattened,
            ReplacedViewNotice, snapshot.Name, OfficeConversionLossKind.Approximation));
        List<ChartLabelBounds>? previousLabels = _renderPassLabels;
        HashSet<(int Series, int Point)>? previousHiddenLabels = _renderPassHiddenLabels;
        ICollection<OfficeDiagnostic>? previousDiagnostics = _renderPassDiagnostics;
        _renderPassLabels = new List<ChartLabelBounds>();
        _renderPassHiddenLabels = null;
        _renderPassDiagnostics = diagnostics;
        CultureInfo? previousCulture = _renderPassCulture;
        _renderPassCulture = options?.Culture;
        try {
            return KeepInsideCanvas(FinishEffects(RenderCore(snapshot, useMinimumCanvas, diagnostics, pointRendered, bandsCounted: bandsCounted), snapshot.Name), snapshot.Name);
        } finally {
            _renderPassLabels = previousLabels;
            _renderPassHiddenLabels = previousHiddenLabels;
            _renderPassDiagnostics = previousDiagnostics;
            _renderPassCulture = previousCulture;
        }
    }

    internal const string ReplacedViewNotice = "The 3-D chart is drawn as a flat 2-D chart because its layout was replaced.";

    /// <summary>Whether a layout that replaces the stored one leaves out the view of a 3-D chart.</summary>
    internal static bool LosesView(OfficeChartLayout? stored, OfficeChartLayout? replacement) =>
        stored?.PlotDetails?.ThreeD != null && replacement != null && replacement.PlotDetails?.ThreeD == null;

    /// <summary>Cuts a chart too small for its margins and markers at its frame, so it can be placed in another drawing.</summary>
    private static OfficeDrawing KeepInsideCanvas(OfficeDrawing drawing, string source) {
        if (!drawing.Shapes.Any(shape => shape.X < 0D || shape.Y < 0D ||
            shape.X + shape.Shape.Width > drawing.Width || shape.Y + shape.Shape.Height > drawing.Height)) return drawing;
        ReportRenderApproximation(source, "The chart is cut off at its frame, which is too small for it.");
        return new OfficeDrawing(drawing.Width, drawing.Height)
            .AddClippedDrawing(drawing, 0D, 0D, OfficeClipPath.Rectangle(drawing.Width, drawing.Height));
    }

    private static OfficeDrawing RenderCore(OfficeChartSnapshot snapshot, bool useMinimumCanvas,
        ICollection<OfficeDiagnostic>? diagnostics, Action<OfficeChartPointPlacement>? pointRendered, IReadOnlyList<OfficeSeries>? surfaceBands = null, int pass = 0, Action<int>? bandsCounted = null) {
        ArgumentNullException.ThrowIfNull(snapshot);
        snapshot = ApplyCalculation(ApplyWaterfall(snapshot));
        OfficeChartSnapshot source = snapshot;
        int reported = diagnostics?.Count ?? 0;
        HashSet<(int Series, int Point)>? missingAreaPoints = GetMissingAreaPoints(snapshot);
        OfficeChartData storedData = snapshot.Data;
        snapshot = ApplyBlankDisplay(snapshot);
        _renderPassHiddenLabels = GetLabelsOverMaximum(snapshot);
        if (missingAreaPoints != null) {
            _renderPassHiddenLabels ??= new HashSet<(int Series, int Point)>();
            _renderPassHiddenLabels.UnionWith(missingAreaPoints);
        }
        snapshot = ApplyVaryColorsByPoint(snapshot);
        snapshot = ApplyValueAxisScales(snapshot);
        if (!IsPieChart(snapshot.ChartType) && !IsDoughnutChart(snapshot.ChartType) &&
            snapshot.Data.Series.Any(series => series.PointExplosions != null))
            throw new NotSupportedException("Point explosions require a pie or doughnut chart.");
        if (HasUnsupportedAreaPointStyles(snapshot)) diagnostics?.Add(OfficeImageExportDiagnostics.Create(
            OfficeDiagnosticSeverity.Warning, OfficeDiagnosticCodes.ChartApproximation, AreaPointStyleWarning,
            snapshot.Name, OfficeConversionLossKind.Approximation));

        double width = useMinimumCanvas ? Math.Max(MinimumChartCanvasWidth, snapshot.Width.ToPoints()) : Math.Max(1D, snapshot.Width.ToPoints());
        double height = useMinimumCanvas ? Math.Max(MinimumChartCanvasHeight, snapshot.Height.ToPoints()) : Math.Max(1D, snapshot.Height.ToPoints());
        OfficeChartStyle style = snapshot.Style;
        OfficeChartLayout layout = WithOfficeLegendSpacing(snapshot.Layout, style, height);
        var drawing = new OfficeDrawing(width, height);

        OfficeChartPointStyle? backgroundFill = style.ShowBackground ? style.BackgroundFill : null;
        AddAreaFill(drawing, backgroundFill, 0D, 0D, width, height);
        AddShape(
            drawing,
            OfficeShape.Rectangle(width, height),
            0D,
            0D,
            style.ShowBackground && backgroundFill == null ? style.BackgroundColor : null,
            style.ShowBorder ? style.BorderColor : null,
            style.ShowBorder ? style.ChartBorderWidth?.ToPoints() ?? 0.75D : 0D,
            style.ChartBorderDashStyle ?? OfficeStrokeDashStyle.Solid);
        double contentTop = 0D;
        Action? drawOverlayTitle = null;
        if (!string.IsNullOrWhiteSpace(snapshot.Title)) {
            double defaultTitleHeight = Math.Min(22D, Math.Max(16D, height * 0.12D));
            string titleFontFamily = style.TitleFontFamily ?? style.FontFamily;
            double titleFontSize = style.TitleFontSize.ToPoints();
            double titleHeight = Math.Min(height, Math.Max(defaultTitleHeight, titleFontSize * 1.25D + 4D));
            double titleTop = Math.Min(layout.TitleTopPadding.ToPoints(), Math.Max(0D, height - titleHeight));
            double titleBoxTop = titleTop;
            OfficeFontStyle titleFontStyle = style.TitleFontStyle ?? OfficeFontStyle.Bold;
            string[] titleLines = layout.PlotDetails?.OfficeAxisSteps == true
                ? WrapChartTitle(snapshot.Title!, titleFontFamily, titleFontSize, titleFontStyle, 0.8D * width) : new[] { snapshot.Title! };
            double titleLineHeight = titleFontSize * 1.17D;
            // A long title leaves at least half of the chart to the plot.
            int titleRows = Math.Max(1, (int)Math.Floor((height / 2D - titleHeight) / titleLineHeight) + 1);
            if (titleLines.Length > titleRows) {
                titleLines = titleLines.Take(titleRows).ToArray();
                ReportRenderApproximation("Title", "The end of the chart title is left out because the chart is too small for it.");
            }
            titleHeight = Math.Min(height, titleHeight + (titleLines.Length - 1) * titleLineHeight);
            double titleLeft = 8D, titleWidth = Math.Max(1D, width - 16D);
            if (layout.TitleLayout is OfficeChartManualLayout titleLayout) {
                // A placed title keeps its automatic size; its box starts where the manual layout puts it.
                titleWidth = Math.Min(width - 4D, titleLines.Max(line => MeasureChartTextWidth(line, titleFontFamily, titleFontSize, titleFontStyle)) + 8D);
                (titleLeft, _) = titleLayout.Resolve(horizontal: true, width, (width - titleWidth) / 2D, titleWidth);
                (double placedTop, _) = titleLayout.Resolve(horizontal: false, height, titleTop, titleHeight);
                titleBoxTop = placedTop;
            }
            Action drawTitle = () => {
                for (int line = 0; line < titleLines.Length; line++)
                    AddChartText(drawing, titleLines[line], titleLeft, titleBoxTop + line * titleLineHeight, titleWidth,
                        Math.Max(1D, titleHeight - 4D - (titleLines.Length - 1) * titleLineHeight), titleFontSize, style.TitleColor,
                        OfficeAlignment.Center, style, titleFontFamily, titleFontStyle);
            };
            if (layout.OverlayTitle) {
                drawOverlayTitle = drawTitle;
            } else {
                drawTitle();
                contentTop = titleHeight + Math.Max(0D, titleTop - 5D);
            }
        }

        if (IsPieChart(snapshot.ChartType) || IsDoughnutChart(snapshot.ChartType)) {
            AddPieSeries(drawing, snapshot, width, height, contentTop, 0D, IsDoughnutChart(snapshot.ChartType), style, layout);
            drawOverlayTitle?.Invoke();
            return drawing;
        }

        if (snapshot.ChartType == OfficeChartType.Funnel) {
            AddFunnelSeries(drawing, snapshot, width, height, contentTop);
            drawOverlayTitle?.Invoke();
            return drawing;
        }

        if (IsHierarchyChart(snapshot.ChartType)) {
            AddHierarchy(drawing, snapshot, layout, width, height, contentTop);
            drawOverlayTitle?.Invoke();
            return drawing;
        }

        OfficeChartSurface? surface = layout.PlotDetails?.ThreeD?.Surface;
        IReadOnlyList<OfficeSeries> legendSeries = surface != null ? surfaceBands ?? Array.Empty<OfficeSeries>()
            : GetWaterfallLegend(snapshot) is IReadOnlyList<OfficeSeries> kinds ? kinds
            : GetPointColoredLegendSeries(snapshot) is IReadOnlyList<OfficeSeries> pointEntries
            ? WithTrendlineLegendEntries(snapshot, style, pointEntries, snapshot.Data.Series)
            : GetRenderableLegendSeries(snapshot, style);
        double topLegendHeight = layout.LegendPosition == OfficeChartLegendPosition.Top
            ? GetSeriesLegendBandHeight(legendSeries, width - 16D, layout)
            : 0D;
        double bottomLegendHeight = layout.LegendPosition == OfficeChartLegendPosition.Bottom
            ? GetSeriesLegendBandHeight(legendSeries, width - 16D, layout)
            : 0D;
        if (topLegendHeight > 0D && layout.LegendLayout == null && surface == null) {
            AddSeriesLegendBand(drawing, legendSeries, 8D, contentTop + 2D, Math.Max(1D, width - 16D), style, layout, snapshot.ChartType);
        }

        if (IsRadarChart(snapshot.ChartType)) {
            AddRadarSeries(drawing, snapshot, width, height, contentTop + topLegendHeight, topLegendHeight, bottomLegendHeight, style, layout, legendSeries);
            drawOverlayTitle?.Invoke();
            return drawing;
        }

        bool barChart = IsBarChart(snapshot.ChartType);
        bool showHorizontalAxis = barChart ? layout.ShowValueAxisLine : layout.ShowCategoryAxisLine;
        bool showVerticalAxis = barChart ? layout.ShowCategoryAxisLine : layout.ShowValueAxisLine;
        bool showHorizontalAxisLabels = barChart ? layout.ShowValueAxisLabels : layout.ShowCategoryAxisLabels;
        bool showVerticalAxisLabels = barChart ? layout.ShowCategoryAxisLabels : layout.ShowValueAxisLabels;
        layout = WithoutPlainUnits(WithDateSlots(snapshot, layout));
        if (layout.PlotDetails is { NameHeight: not null } named)
            layout = layout with { PlotDetails = named with { NameHeight = height - contentTop - topLegendHeight - bottomLegendHeight } };
        layout = WithOfficeAxisSteps(snapshot, layout, width, height, contentTop, topLegendHeight, bottomLegendHeight,
            GetSeriesLegendWidth(legendSeries, width, layout), IsPercentStackedBarOrColumnChart(snapshot.ChartType));
        SecondaryAxisRenderContext secondaryAxis = CreateSecondaryAxisRenderContext(
            snapshot, layout, barChart, barChart ? showHorizontalAxisLabels : showVerticalAxisLabels);
        bool hasSecondaryAxis = secondaryAxis.HasSeries;
        // An axis read from a file has a look of its own and is there whether or not the primary one is.
        OfficeChartSecondaryAxisLook? secondaryLook = hasSecondaryAxis ? layout.SecondaryValueAxis?.Look : null;
        OfficeChartStyle secondaryStyle = GetSecondaryAxisStyle(style, layout);
        bool showSecondaryLabels = hasSecondaryAxis && (secondaryLook != null
            ? !secondaryLook.Deleted && secondaryLook.Labels != OfficeChartAxisTickLabelPosition.None : layout.ShowValueAxis && layout.ShowValueAxisLabels);
        bool secondaryLabelsLow = showSecondaryLabels && secondaryLook?.Labels == OfficeChartAxisTickLabelPosition.Low;
        if (secondaryLook != null && GetOnlyValueAxis(layout) == OfficeChartAxisGroup.Secondary) {
            showHorizontalAxisLabels &= !barChart;
            showVerticalAxisLabels &= barChart;
        }
        bool hasSecondaryAxisTitle = hasSecondaryAxis && (secondaryLook != null ? !secondaryLook.Deleted : layout.ShowValueAxis) &&
            !string.IsNullOrWhiteSpace(layout.SecondaryValueAxis?.Title);
        ValueRange axisRange = GetPrimaryValueAxisRange(snapshot, layout, barChart, hasSecondaryAxis);
        // Each axis sits where it crosses the perpendicular axis: 0 is the bottom or left plot edge, 1 the top or right.
        AxisCrossings crossings = GetAxisCrossings(snapshot, layout, barChart, axisRange);
        bool horizontalAxisCrossesAtMaximum = crossings.Horizontal >= 1D;
        bool verticalAxisCrossesAtMaximum = crossings.Vertical >= 1D;
        bool horizontalAxisLabelsHigh = layout.HorizontalAxisTickLabelPosition == OfficeChartAxisTickLabelPosition.High ||
            (layout.HorizontalAxisTickLabelPosition == OfficeChartAxisTickLabelPosition.NextTo && horizontalAxisCrossesAtMaximum);
        bool verticalAxisLabelsHigh = layout.VerticalAxisTickLabelPosition == OfficeChartAxisTickLabelPosition.High ||
            (layout.VerticalAxisTickLabelPosition == OfficeChartAxisTickLabelPosition.NextTo && verticalAxisCrossesAtMaximum);
        bool endsBeforeCalendar = !barChart && layout.PlotDetails?.DateSlots?.CalendarSlot >= layout.PlotDetails?.DateSlots?.Count;
        // "Next to axis" labels follow an axis that crosses inside the plot, as Office draws them beside a zero line.
        bool horizontalAxisLabelsAtAxis = layout.HorizontalAxisTickLabelPosition == OfficeChartAxisTickLabelPosition.NextTo &&
            crossings.Horizontal > 0D && crossings.Horizontal < 1D;
        bool verticalAxisLabelsAtAxis = layout.VerticalAxisTickLabelPosition == OfficeChartAxisTickLabelPosition.NextTo &&
            crossings.Vertical > 0D && crossings.Vertical < 1D;
        // Office keeps the labels of an axis that crosses at zero, or at 1 on a logarithmic axis, on its low side even where
        // that is the end of the plot.
        if (horizontalAxisLabelsHigh && !barChart && layout.HorizontalAxisTickLabelPosition == OfficeChartAxisTickLabelPosition.NextTo &&
            CrossesAutomaticallyAtMaximum(layout, crossings.Horizontal, horizontal: true)) {
            horizontalAxisLabelsHigh = false;
            horizontalAxisLabelsAtAxis = true;
        }
        if (verticalAxisLabelsHigh && (barChart || endsBeforeCalendar || IsScatterChart(snapshot.ChartType)) &&
            layout.VerticalAxisTickLabelPosition == OfficeChartAxisTickLabelPosition.NextTo &&
            CrossesAutomaticallyAtMaximum(layout, crossings.Vertical, horizontal: false)) {
            verticalAxisLabelsHigh = false;
            verticalAxisLabelsAtAxis = true;
        }
        if (layout.ReverseCategoryAxis && IsOfficeChart(layout) && !IsScatterChart(snapshot.ChartType)) {
            // Low is the side of the first category and high that of the last one, so both change sides with the categories.
            if (barChart && layout.HorizontalAxisTickLabelPosition != OfficeChartAxisTickLabelPosition.NextTo)
                horizontalAxisLabelsHigh = layout.HorizontalAxisTickLabelPosition == OfficeChartAxisTickLabelPosition.Low;
            else if (!barChart && layout.VerticalAxisTickLabelPosition != OfficeChartAxisTickLabelPosition.NextTo)
                verticalAxisLabelsHigh = layout.VerticalAxisTickLabelPosition == OfficeChartAxisTickLabelPosition.Low;
        }
        bool replacesCategoryLabels = ReplacesCategoryLabels(snapshot, layout);
        if (!barChart && (replacesCategoryLabels || GetCategoryLevels(snapshot, layout) is { Joined: false })) {
            // A data table stays below the plot wherever the axis crosses, and so do nested names of a flat chart unless their labels are placed high.
            horizontalAxisLabelsHigh = !replacesCategoryLabels && layout.HorizontalAxisTickLabelPosition == OfficeChartAxisTickLabelPosition.High;
            horizontalAxisLabelsAtAxis &= layout.PlotDetails?.ThreeD != null && !replacesCategoryLabels && crossings.Horizontal < 1D;
        }
        ValueRange secondaryAxisRange = secondaryAxis.Range;
        double? valueAxisMajorUnit = GetValueAxisMajorUnit(layout, horizontal: barChart);
        IReadOnlyList<double> valueAxisMajorTicks = GetValueAxisMajorTicks(axisRange, valueAxisMajorUnit);
        double? valueAxisMinorUnit = GetValueAxisMinorUnit(layout, horizontal: barChart);
        IReadOnlyList<double> valueAxisMinorTicks = GetLogarithmicMinorTicks(layout, barChart, axisRange) ?? GetValueAxisMinorTicks(axisRange, valueAxisMinorUnit, valueAxisMajorTicks,
            layout.PlotDetails?.OfficeAxisSteps == true && GetShowValueMinorGridLines(style) ||
            (barChart ? layout.HorizontalAxisMinorTickMark != OfficeChartAxisTickMark.None :
                layout.VerticalAxisMinorTickMark != OfficeChartAxisTickMark.None));
        bool valueAxisUsesPercentDefaults =
            IsPercentStackedBarOrColumnChart(snapshot.ChartType) ||
            IsPercentStackedLineChart(snapshot.ChartType) ||
            IsPercentStackedAreaChart(snapshot.ChartType);
        double verticalAxisLabelBandWidth = showVerticalAxisLabels
            ? GetVerticalAxisLabelBandWidth(snapshot, axisRange, valueAxisMajorTicks, layout, valueAxisUsesPercentDefaults, horizontalValueAxis: barChart, width)
            : 28D;
        double horizontalValueAxisLabelWidth = GetHorizontalValueAxisLabelWidth(axisRange, valueAxisMajorTicks, layout, valueAxisUsesPercentDefaults);
        double horizontalAxisTopLabelHeight = showHorizontalAxisLabels &&
            (horizontalAxisLabelsHigh || (barChart && hasSecondaryAxis && secondaryLook == null)) ? 15D : 0D;
        // What value labels above the bars need beyond the room of 10-point ones.
        double extraHighLabelHeight = barChart && horizontalAxisLabelsHigh && layout.ShowValueAxis
            ? Math.Max(0D, GetAxisLabelBoxHeight(WithValueAxisText(layout, horizontal: true)) - 13D) : 0D;
        if (horizontalAxisTopLabelHeight > 0D) horizontalAxisTopLabelHeight += extraHighLabelHeight;
        double extraSecondaryLabelHeight = GetExtraSecondaryLabelHeight(layout);
        if (barChart && secondaryLook != null && showSecondaryLabels && !secondaryLabelsLow)
            horizontalAxisTopLabelHeight = Math.Max(horizontalAxisTopLabelHeight, 15D + extraSecondaryLabelHeight + GetSecondaryUnitHeight(layout));
        double secondaryAxisLabelBandWidth = secondaryAxis.LabelBandWidth;
        var units = new UnitBands(layout, barChart, width, height, verticalAxisLabelsHigh, horizontalAxisLabelsHigh, secondaryLabelsLow,
            showVerticalAxisLabels && !barChart ? MeasureTickLabels(axisRange, valueAxisMajorTicks, layout, valueAxisUsesPercentDefaults) : 0D,
            showSecondaryLabels && !barChart ? MeasureTickLabels(secondaryAxisRange, secondaryAxis.MajorTicks, secondaryAxis.Layout, secondaryAxis.UsesPercentDefaults) : 0D,
            hasSecondaryAxis);
        horizontalAxisTopLabelHeight += units.Above;
        double verticalAxisRightLabelWidth = Math.Max(
            showVerticalAxisLabels && verticalAxisLabelsHigh ? verticalAxisLabelBandWidth + 8D + GetVerticalLevelBand(snapshot, layout) : 0D,
            !barChart && secondaryAxisLabelBandWidth > 0D && !secondaryLabelsLow ? secondaryAxisLabelBandWidth + 8D : 0D);
        double unitsRight = units.Right(verticalAxisRightLabelWidth + 5D);
        verticalAxisRightLabelWidth += unitsRight;
        // Vertical axis titles read bottom to top in their own band beside the tick labels,
        // so they never collide with display-unit labels or data labels above the plot.
        double verticalAxisTitleBand = HasVerticalAxisTitle(snapshot.ChartType, layout) ? GetAxisTitleBandHeight(layout, GetVerticalAxisTitle(snapshot.ChartType, layout)) : 0D;
        double secondaryTitleBand = hasSecondaryAxisTitle ? GetAxisTitleBandHeight(layout, layout.SecondaryValueAxis!.Title) : 0D;
        double secondaryVerticalTitleBand = barChart ? 0D : secondaryTitleBand, secondaryHorizontalTitleHeight = barChart ? secondaryTitleBand : 0D;
        // A display-unit label ("Thousands") sits above the top tick label and needs a little more room.
        double displayUnitBand = !barChart && (showVerticalAxisLabels && layout.ShowValueAxis &&
            !string.IsNullOrWhiteSpace(layout.VerticalAxisDisplayUnitLabel) || showSecondaryLabels && layout.SecondaryValueAxis?.DisplayUnitLabel != null) ? 4D : 0D;
        if (displayUnitBand > 0D) displayUnitBand += Math.Max(
            showVerticalAxisLabels && layout.ShowValueAxis && !string.IsNullOrWhiteSpace(layout.VerticalAxisDisplayUnitLabel) ? GetExtraUnitLabelHeight(WithValueAxisText(layout, horizontal: false)) : 0D,
            showSecondaryLabels && layout.SecondaryValueAxis?.DisplayUnitLabel != null ? GetExtraUnitLabelHeight(secondaryAxis.Layout) : 0D);
        double plotTop = 18D + displayUnitBand + contentTop + topLegendHeight +
            secondaryHorizontalTitleHeight + horizontalAxisTopLabelHeight;
        double legendWidth = GetSeriesLegendWidth(legendSeries, width, layout);
        bool leftLegend = layout.LegendPosition == OfficeChartLegendPosition.Left;
        // Labels drawn beside an axis inside the plot need no band outside it.
        double verticalAxisLabelBandReserve = showVerticalAxisLabels && verticalAxisLabelsAtAxis ? 0D : verticalAxisLabelBandWidth;
        double plainLabelBandReserve = verticalAxisLabelBandReserve;
        double primaryUnitLeft = units.PrimaryLeft(verticalAxisLabelBandReserve), secondaryUnitLeft = units.SecondaryLeft(secondaryAxisLabelBandWidth);
        double unitsLeft = primaryUnitLeft + secondaryUnitLeft;
        verticalAxisLabelBandReserve = Math.Max(verticalAxisLabelBandReserve + (verticalAxisLabelsHigh ? 0D : GetVerticalLevelBand(snapshot, layout)) + unitsLeft,
            GetDataTableNameWidth(snapshot, layout) - verticalAxisTitleBand);
        // Secondary labels placed low stand outside those of the primary axis.
        double lowSecondaryBand = secondaryLabelsLow ? barChart ? 13D + extraSecondaryLabelHeight + GetSecondaryUnitHeight(layout) : secondaryAxisLabelBandWidth + 4D : 0D;
        if (!barChart) verticalAxisLabelBandReserve += lowSecondaryBand;
        double plotLeft = 8D + verticalAxisTitleBand + verticalAxisLabelBandReserve + (leftLegend ? legendWidth : 0D);
        double plotRight = 12D + secondaryVerticalTitleBand + verticalAxisRightLabelWidth + (leftLegend ? 0D : legendWidth);
        double nameOverhang = GetNameOverhang(snapshot, layout, plotLeft, Math.Max(20D, width - plotLeft - plotRight));
        verticalAxisLabelBandReserve += nameOverhang;
        plotLeft += nameOverhang;
        double horizontalAxisTitleHeight = HasHorizontalAxisTitle(snapshot.ChartType, layout) ? GetAxisTitleBandHeight(layout, GetHorizontalAxisTitle(snapshot.ChartType, layout)) : 0D;
        // Category labels need about 20 pt below the plot; a bottom legend follows them directly.
        // The size of bubbles follows the plot of Office, so theirs is as high.
        double plotBottom = (bottomLegendHeight > 0D ? 28D : layout.PlotDetails?.BubbleDiameter != null ? OfficePlotBottomMargin : 40D) -
            (showHorizontalAxisLabels && horizontalAxisLabelsAtAxis ? 20D : 0D) + horizontalAxisTitleHeight + bottomLegendHeight;
        // A funnel has no value axis whose labels would need room.
        if (layout.PlotDetails?.FitsLabelsInBars == true && !showHorizontalAxisLabels) plotBottom -= bottomLegendHeight > 0D ? 16D : 28D;
        double minimumPlotWidth = Math.Min(20D, width);
        double extraCategoryBand = GetExtraCategoryBand(snapshot, layout, Math.Max(minimumPlotWidth, width - plotLeft - plotRight));
        // Labels placed high or beside an axis inside the plot need no room below it.
        double labelBandAbove = !barChart && horizontalAxisLabelsHigh && !IsScatterChart(snapshot.ChartType)
            ? GetExtraLabelBand(snapshot, layout, Math.Max(minimumPlotWidth, width - plotLeft - plotRight)) : 0D;
        double labelBandBelow = layout.PlotDetails?.DataTable == null && !barChart && (horizontalAxisLabelsHigh || horizontalAxisLabelsAtAxis) ? 0D : extraCategoryBand - labelBandAbove;
        if (barChart) labelBandBelow += lowSecondaryBand;
        labelBandBelow += units.Below;
        plotBottom += labelBandBelow;
        plotTop += labelBandAbove;
        double minimumPlotHeight = Math.Min(20D, height);
        if (plotLeft + plotRight > width - minimumPlotWidth) {
            double marginScale = Math.Max(0D, width - minimumPlotWidth) / (plotLeft + plotRight);
            plotLeft *= marginScale; plotRight *= marginScale;
        }
        if (plotTop + plotBottom > height - minimumPlotHeight) {
            double marginScale = Math.Max(0D, height - minimumPlotHeight) / (plotTop + plotBottom);
            plotTop *= marginScale; plotBottom *= marginScale;
        }
        double plotWidth = Math.Max(minimumPlotWidth, width - plotLeft - plotRight);
        double plotHeight = Math.Max(minimumPlotHeight, height - plotTop - plotBottom);
        if (layout.PlotAreaLayout is OfficeChartManualLayout plotAreaLayout) {
            // An outer rectangle includes the axis labels and titles beside the plot; an inner one is the plot itself.
            double insetLeft = verticalAxisTitleBand + verticalAxisLabelBandReserve;
            double insetRight = verticalAxisRightLabelWidth + secondaryVerticalTitleBand;
            double insetTop = horizontalAxisTopLabelHeight + labelBandAbove + secondaryHorizontalTitleHeight;
            double insetBottom = horizontalAxisTitleHeight + labelBandBelow +
                (showHorizontalAxisLabels && !horizontalAxisLabelsHigh && !horizontalAxisLabelsAtAxis ? 20D : 0D);
            bool outer = plotAreaLayout.Target == OfficeChartLayoutTarget.Outer;
            if (!outer) insetLeft = insetRight = insetTop = insetBottom = 0D;
            (double placedLeft, double placedWidth) = plotAreaLayout.Resolve(horizontal: true, width,
                plotLeft - insetLeft, plotWidth + insetLeft + insetRight);
            (double placedTop, double placedHeight) = plotAreaLayout.Resolve(horizontal: false, height,
                plotTop - insetTop, plotHeight + insetTop + insetBottom);
            plotLeft = placedLeft + insetLeft;
            plotTop = placedTop + insetTop;
            plotWidth = Math.Max(minimumPlotWidth, placedWidth - insetLeft - insetRight);
            plotHeight = Math.Max(minimumPlotHeight, placedHeight - insetTop - insetBottom);
        }
        double maximumBubbleDiameter = IsScatterChart(snapshot.ChartType)
            ? layout.PlotDetails?.BubbleDiameter ?? GetBubbleMaximumDiameter(snapshot, plotWidth, plotHeight)
            : 0D;
        GetBubblePlotPadding(snapshot, maximumBubbleDiameter,
            plotWidth, plotHeight, out double horizontalBubblePadding,
            out double verticalBubblePadding);
        double numericPlotLeft = plotLeft + horizontalBubblePadding;
        double numericPlotTop = plotTop + verticalBubblePadding;
        double numericPlotWidth = Math.Max(
            1D, plotWidth - horizontalBubblePadding * 2D);
        double numericPlotHeight = Math.Max(
            1D, plotHeight - verticalBubblePadding * 2D);
        double plotBottomY = plotTop + plotHeight;
        double horizontalAxisY = crossings.Horizontal <= 0D ? plotBottomY : crossings.Horizontal >= 1D ? plotTop :
            numericPlotTop + numericPlotHeight * (1D - crossings.Horizontal);
        double axisLabelWidth = Math.Max(12D, verticalAxisLabelBandWidth);
        double axisLabelLeft = (leftLegend ? legendWidth + 2D : 2D) + verticalAxisTitleBand;
        double verticalAxisTitleLeft = (leftLegend ? legendWidth : 0D) + 4D;
        if (layout.PlotAreaLayout != null || !barChart && lowSecondaryBand > 0D || verticalAxisLabelBandReserve > plainLabelBandReserve) {
            // A placed plot carries its left labels and axis title with it.
            axisLabelLeft = plotLeft - 6D - axisLabelWidth;
            verticalAxisTitleLeft = axisLabelLeft - (barChart ? 0D : lowSecondaryBand) - unitsLeft - verticalAxisTitleBand + 2D;
        }
        double axisLabelRight = plotLeft + plotWidth + 4D;
        double axisLabelRightWidth = Math.Max(12D,
            hasSecondaryAxis && !barChart ? secondaryAxisLabelBandWidth : verticalAxisLabelBandWidth);
        double verticalAxisX = crossings.Vertical <= 0D ? plotLeft : crossings.Vertical >= 1D ? plotLeft + plotWidth :
            numericPlotLeft + numericPlotWidth * crossings.Vertical;
        if (verticalAxisLabelsAtAxis) {
            axisLabelWidth = Math.Max(1D, Math.Min(axisLabelWidth, verticalAxisX - 8D));
            axisLabelLeft = verticalAxisX - 6D - axisLabelWidth;
        }
        // Labels beside an axis inside the plot sit just past the axis line instead of past the plot edge.
        double horizontalAxisLabelBaseY = horizontalAxisLabelsAtAxis ? horizontalAxisY : plotBottomY;

        AddAreaFill(drawing, style.PlotAreaFill, plotLeft, plotTop, plotWidth, plotHeight);
        if (style.PlotAreaBackgroundColor.HasValue || style.PlotAreaBorderColor.HasValue) {
            AddShape(
                drawing,
                OfficeShape.Rectangle(plotWidth, plotHeight),
                plotLeft,
                plotTop,
                style.PlotAreaFill == null ? style.PlotAreaBackgroundColor : null,
                style.PlotAreaBorderColor,
                style.PlotAreaBorderColor.HasValue ? style.PlotAreaBorderWidth?.ToPoints() ?? 0.75D : 0D,
                style.PlotAreaBorderDashStyle ?? OfficeStrokeDashStyle.Solid);
        }

        double tableLeft = plotLeft, tableWidth = plotWidth, tableOffset = 0D;
        if (layout.PlotDetails?.ThreeD is { } threeD) {
            // The space of a 3-D chart comes closer to its labels than a flat plot does, unless its place is stored.
            double spaceLeft = plotLeft, spaceTop = plotTop, spaceWidth = plotWidth, spaceHeight = plotHeight;
            if (layout.PlotAreaLayout == null) {
                double labelRoom = showVerticalAxisLabels && !verticalAxisLabelsHigh ? valueAxisMajorTicks.Select(tick => MeasureAxisLabelWidth(FormatAxisLabel(GetAxisSourceValue(tick, layout, false),
                    layout, valueAxisUsesPercentDefaults, layout.VerticalAxisNumberFormat, layout.VerticalAxisDisplayUnitDivisor), WithValueAxisText(layout, horizontal: false))).DefaultIfEmpty(0D).Max() : 0D;
                spaceLeft = Math.Max(0D, barChart ? plotLeft - 4D : plotLeft - verticalAxisLabelBandReserve + labelRoom + 7D + (verticalAxisLabelsHigh ? 0D : units.VerticalWidth));
                spaceTop = Math.Max(0D, plotTop - 0.5D);
                spaceWidth = Math.Max(minimumPlotWidth, plotLeft + plotWidth - (barChart ? 7D : 5D) - spaceLeft);
                // Seen from behind, the labels and the unit stand on the other side, and so does a part of their room. Those of an axis between the columns stay on its left.
                bool betweenColumns = crossings.Vertical > 0D && crossings.Vertical < 1D && layout.VerticalAxisTickLabelPosition == OfficeChartAxisTickLabelPosition.NextTo;
                if (!barChart && !betweenColumns && !threeD.RightAngles && Math.Cos(threeD.Rotation * Math.PI / 180D) < 0D)
                    spaceLeft = verticalAxisLabelsHigh ? spaceLeft + verticalAxisRightLabelWidth : Math.Max(0D, spaceLeft - 2.5D - units.VerticalWidth);
                // Names away from the left side and below the chart need no room there.
                if (barChart && (verticalAxisLabelsHigh || verticalAxisLabelsAtAxis)) {
                    double end = spaceLeft + spaceWidth;
                    spaceLeft = Math.Max(0D, spaceLeft - verticalAxisLabelBandReserve + ThreeDBarInset);
                    spaceWidth = Math.Max(minimumPlotWidth, end - spaceLeft);
                }
                // Titles keep a little more distance from the labels than those of a flat chart.
                if (HasVerticalAxisTitle(snapshot.ChartType, layout)) {
                    spaceLeft += ThreeDTitleGap;
                    spaceWidth = Math.Max(minimumPlotWidth, spaceWidth - ThreeDTitleGap);
                }
                spaceHeight = Math.Min(height - spaceTop, plotHeight + (barChart ? 15D : 12D) - (HasHorizontalAxisTitle(snapshot.ChartType, layout) ? ThreeDTitleGap : 0D));
                if (!barChart && showHorizontalAxisLabels && horizontalAxisLabelsHigh && !HasHorizontalAxisTitle(snapshot.ChartType, layout))
                    spaceHeight = Math.Max(spaceHeight, Math.Min(height - bottomLegendHeight - 8D - spaceTop, spaceHeight + PlainLabelBand - 4D));
                // The names along an edge that runs away from the reader stand beside it and need no room below.
                if (!barChart && !threeD.RightAngles && GetSeriesAxisLabels(snapshot, threeD).Count == 0 && !HasHorizontalAxisTitle(snapshot.ChartType, layout)) {
                    ThreeDSpace plain = CreateUntitledThreeDSpace(new OfficeDrawing(1D, 1D), snapshot, layout, threeD, spaceLeft, spaceTop, spaceWidth, spaceHeight);
                    if (IsSteep(plain.Project(new OfficeChartSpacePoint(0D, 0D, plain.Front)), plain.Project(new OfficeChartSpacePoint(1D, 0D, plain.Front))))
                        spaceHeight = Math.Max(spaceHeight, Math.Min(height - bottomLegendHeight - 16D - spaceTop, spaceHeight + 12D));
                }
                if (replacesCategoryLabels) {
                    // The table hangs on the front edge of the floor, or stands below the names along a floor that is seen askew.
                    tableOffset = spaceTop + spaceHeight - plotBottomY;
                    if (threeD.RightAngles) (spaceLeft, spaceWidth) = (plotLeft, plotWidth);
                    else spaceHeight = Math.Max(minimumPlotHeight, spaceHeight - ThreeDTableGap);
                }
            }
            layout = WithThreeDAxisSteps(snapshot, style, layout, threeD, barChart, crossings, spaceLeft, spaceTop, spaceWidth, spaceHeight);
            axisRange = GetPrimaryValueAxisRange(snapshot, layout, barChart, hasSecondaryAxis);
            valueAxisMajorTicks = GetValueAxisMajorTicks(axisRange, valueAxisMajorUnit);
            valueAxisMinorTicks = GetLogarithmicMinorTicks(layout, barChart, axisRange) ?? GetValueAxisMinorTicks(axisRange, valueAxisMinorUnit, valueAxisMajorTicks,
                GetShowValueMinorGridLines(style) || (barChart ? layout.HorizontalAxisMinorTickMark : layout.VerticalAxisMinorTickMark) != OfficeChartAxisTickMark.None);
            if (surface != null) {
                // The bands follow the steps of the axis, and those the room that their legend leaves.
                IReadOnlyList<OfficeSeries> bands = GetSurfaceLegendEntries(layout, surface, GetSurfaceLevels(axisRange, valueAxisMajorTicks));
                if (pass < 3 && !bands.Select(band => band.Name).SequenceEqual(legendSeries.Select(band => band.Name))) {
                    // What this pass reported is reported again by the next one.
                    foreach (OfficeDiagnostic repeated in diagnostics?.Skip(reported).ToArray() ?? Array.Empty<OfficeDiagnostic>()) diagnostics!.Remove(repeated);
                    return RenderCore(source, useMinimumCanvas, diagnostics, pointRendered, bands, pass + 1, bandsCounted);
                }
                legendSeries = bands;
                bandsCounted?.Invoke(bands.Count);
                if (topLegendHeight > 0D && layout.LegendLayout == null)
                    AddSeriesLegendBand(drawing, legendSeries, 8D, contentTop + 2D, Math.Max(1D, width - 16D), style, layout, snapshot.ChartType);
            }
            ThreeDSpace? space = AddThreeDPlot(drawing, snapshot, style, layout, threeD, axisRange, valueAxisMajorTicks, valueAxisMinorTicks,
                GetAxisCrossings(snapshot, layout, barChart, axisRange), valueAxisUsesPercentDefaults, barChart ? horizontalAxisLabelsHigh : verticalAxisLabelsHigh,
                spaceLeft, spaceTop, spaceWidth, spaceHeight, pointRendered);
            double? titleCenter = null;
            double titleTop = plotTop;
            if (space != null) {
                OfficePoint from = space.Project(new OfficeChartSpacePoint(0D, space.Bottom, space.Front)), to = space.Project(new OfficeChartSpacePoint(1D, space.Bottom, space.Front));
                if (replacesCategoryLabels && threeD.RightAngles && from.X != to.X) (tableLeft, tableWidth) = (Math.Min(from.X, to.X), Math.Abs(to.X - from.X));
                // The titles stand at the middle of their axes.
                if (!IsSteep(from, to)) titleCenter = (from.X + to.X) / 2D;
                (double side, double depth) = GetUprightAxis(space, GetAxisCrossings(snapshot, layout, barChart, axisRange));
                titleTop = space.Project(new OfficeChartSpacePoint(side, space.Height / 2D, depth)).Y - plotHeight / 2D;
            }
            AddAxisTitles(drawing, layout.ShowValueAxis && !barChart ? layout.ValueAxisTitle : barChart && layout.ShowCategoryAxis ? layout.CategoryAxisTitle : null,
                layout.ShowCategoryAxis && !barChart ? layout.CategoryAxisTitle : barChart && layout.ShowValueAxis ? layout.ValueAxisTitle : null,
                plotLeft, titleTop, plotBottomY + labelBandBelow, plotWidth, plotHeight, style, layout, verticalAxisTitleLeft, titleCenter);
            return Finish();
        }

        OfficeColor horizontalAxisColor = barChart ? GetValueAxisColor(style) : GetCategoryAxisColor(style);
        OfficeColor verticalAxisColor = barChart ? GetCategoryAxisColor(style) : GetValueAxisColor(style);
        // The separators of nested names stand in for tick marks.
        bool nested = GetCategoryLevels(snapshot, layout) is { Joined: false };
        double horizontalAxisLineWidth = barChart ? GetValueAxisLineWidth(style) : GetCategoryAxisLineWidth(style);
        double verticalAxisLineWidth = barChart ? GetCategoryAxisLineWidth(style) : GetValueAxisLineWidth(style);
        OfficeStrokeDashStyle horizontalAxisLineDashStyle = barChart ? GetValueAxisLineDashStyle(style) : GetCategoryAxisLineDashStyle(style);
        OfficeStrokeDashStyle verticalAxisLineDashStyle = barChart ? GetCategoryAxisLineDashStyle(style) : GetValueAxisLineDashStyle(style);
        // Gridlines go under the axes, which may cross anywhere on the plot.
        if (GetShowCategoryMinorGridLines(style)) {
            AddCategoryGridLines(drawing, snapshot, layout, barChart,
                barChart ? plotLeft : numericPlotLeft, plotTop,
                barChart ? plotWidth : numericPlotWidth, plotHeight, minor: true,
                GetCategoryMinorGridLineColor(style), GetCategoryMinorGridLineWidth(style),
                GetCategoryMinorGridLineDashStyle(style));
        }

        if (GetShowValueMinorGridLines(style)) {
            if (barChart) {
                if (valueAxisMinorTicks.Count > 0) {
                    AddVerticalValueGridLines(
                        drawing,
                        plotLeft,
                        plotTop,
                        plotWidth,
                        plotHeight,
                        axisRange,
                        valueAxisMinorTicks,
                        GetValueMinorGridLineColor(style),
                        GetValueMinorGridLineWidth(style),
                        GetValueMinorGridLineDashStyle(style));
                } else {
                    AddVerticalGridLines(
                        drawing,
                        plotLeft,
                        plotTop,
                        plotWidth,
                        plotHeight,
                        divisions: 8,
                        startIndex: 1,
                        step: 2,
                        GetValueMinorGridLineColor(style),
                        GetValueMinorGridLineWidth(style),
                        GetValueMinorGridLineDashStyle(style));
                }
            } else {
                if (valueAxisMinorTicks.Count > 0) {
                    AddHorizontalValueGridLines(
                        drawing,
                        plotLeft,
                        numericPlotTop,
                        plotWidth,
                        numericPlotHeight,
                        axisRange,
                        valueAxisMinorTicks,
                        GetValueMinorGridLineColor(style),
                        GetValueMinorGridLineWidth(style),
                        GetValueMinorGridLineDashStyle(style));
                } else {
                    AddHorizontalGridLines(
                        drawing,
                        plotLeft,
                        numericPlotTop,
                        plotWidth,
                        numericPlotHeight,
                        divisions: 8,
                        startIndex: 1,
                        step: 2,
                        GetValueMinorGridLineColor(style),
                        GetValueMinorGridLineWidth(style),
                        GetValueMinorGridLineDashStyle(style));
                }
            }
        }

        if (GetShowCategoryGridLines(style)) {
            AddCategoryGridLines(drawing, snapshot, layout, barChart,
                barChart ? plotLeft : numericPlotLeft, plotTop,
                barChart ? plotWidth : numericPlotWidth, plotHeight, minor: false,
                GetCategoryGridLineColor(style), GetCategoryGridLineWidth(style),
                GetCategoryGridLineDashStyle(style));
        }

        // The gridline at the low end shows where the other axis crosses further up.
        if (GetShowValueGridLines(style)) {
            if (barChart) {
                AddVerticalValueGridLines(
                    drawing,
                    plotLeft,
                    plotTop,
                    plotWidth,
                    plotHeight,
                    axisRange,
                    valueAxisMajorTicks,
                    GetValueGridLineColor(style),
                    GetValueGridLineWidth(style),
                    GetValueGridLineDashStyle(style), IsOfficeChart(layout) && crossings.Vertical > 0D);
            } else {
                AddHorizontalValueGridLines(
                    drawing,
                    plotLeft,
                    numericPlotTop,
                    plotWidth,
                    numericPlotHeight,
                    axisRange,
                    valueAxisMajorTicks,
                    GetValueGridLineColor(style),
                    GetValueGridLineWidth(style),
                    GetValueGridLineDashStyle(style), IsOfficeChart(layout) && crossings.Horizontal > 0D);
            }
        }

        if (hasSecondaryAxis) AddSecondaryGridlines(drawing, secondaryAxis, layout, plotLeft, plotTop, plotWidth, plotHeight);

        if (showHorizontalAxis) {
            AddShape(drawing, OfficeShape.Line(0D, 0D, plotWidth, 0D), plotLeft, horizontalAxisY, null, horizontalAxisColor, horizontalAxisLineWidth, horizontalAxisLineDashStyle);
            if (barChart) {
                AddHorizontalValueAxisMajorTickMarks(
                    drawing,
                    plotLeft,
                    horizontalAxisY,
                    plotWidth,
                    axisRange,
                    valueAxisMajorTicks,
                    layout.HorizontalAxisMajorTickMark,
                    horizontalAxisColor,
                    horizontalAxisLineWidth,
                    positiveOutside: !horizontalAxisCrossesAtMaximum);
            } else if (IsScatterChart(snapshot.ChartType)) {
                // Scatter x axes are value axes: tick marks sit on the same round values as their labels.
                ValueRange scatterTickRange = ApplyValueAxisScale(GetScatterPointRanges(
                    GetRenderableScatterSeries(snapshot).Select(item => item.Series).ToList(),
                    GetScatterXValues(snapshot.Data.Categories)).XRange, layout, horizontal: true);
                AddHorizontalValueAxisMajorTickMarks(
                    drawing,
                    numericPlotLeft,
                    horizontalAxisY,
                    numericPlotWidth,
                    scatterTickRange,
                    GetValueAxisMajorTicks(scatterTickRange, GetValueAxisMajorUnit(layout, horizontal: true)),
                    layout.HorizontalAxisMajorTickMark,
                    horizontalAxisColor,
                    horizontalAxisLineWidth,
                    positiveOutside: !horizontalAxisCrossesAtMaximum);
            } else {
                AddHorizontalAxisMajorTickMarks(
                    drawing,
                    numericPlotLeft,
                    horizontalAxisY,
                    numericPlotWidth,
                    nested ? OfficeChartAxisTickMark.None : layout.HorizontalAxisMajorTickMark,
                    horizontalAxisColor,
                    horizontalAxisLineWidth,
                    positiveOutside: !horizontalAxisCrossesAtMaximum,
                    intervals: GetCategoryTickIntervals(snapshot, layout),
                    fractions: GetDateTickFractions(snapshot, layout, numericPlotWidth, horizontalBars: false));
            }

            if (barChart && valueAxisMinorTicks.Count > 0) {
                AddHorizontalValueAxisMinorTickMarks(
                    drawing,
                    plotLeft,
                    horizontalAxisY,
                    plotWidth,
                    axisRange,
                    valueAxisMinorTicks,
                    layout.HorizontalAxisMinorTickMark,
                    horizontalAxisColor,
                    horizontalAxisLineWidth,
                    positiveOutside: !horizontalAxisCrossesAtMaximum);
            } else if (IsScatterChart(snapshot.ChartType) && layout.HorizontalAxisLogBase.HasValue) {
                // A logarithmic X axis has its minor marks at 2 to 9 times each power, as Office draws them.
                ValueRange scatterTickRange = ApplyValueAxisScale(GetScatterPointRanges(
                    GetRenderableScatterSeries(snapshot).Select(item => item.Series).ToList(),
                    GetScatterXValues(snapshot.Data.Categories)).XRange, layout, horizontal: true);
                AddHorizontalValueAxisMinorTickMarks(
                    drawing,
                    numericPlotLeft,
                    horizontalAxisY,
                    numericPlotWidth,
                    scatterTickRange,
                    GetLogarithmicMinorTicks(layout, horizontal: true, scatterTickRange)!,
                    layout.HorizontalAxisMinorTickMark,
                    horizontalAxisColor,
                    horizontalAxisLineWidth,
                    positiveOutside: !horizontalAxisCrossesAtMaximum);
            } else {
                AddHorizontalAxisMinorTickMarks(
                    drawing,
                    numericPlotLeft,
                    horizontalAxisY,
                    numericPlotWidth,
                    layout.HorizontalAxisMinorTickMark,
                    horizontalAxisColor,
                    horizontalAxisLineWidth,
                    positiveOutside: !horizontalAxisCrossesAtMaximum,
                    intervals: barChart || IsScatterChart(snapshot.ChartType) ? 4 : GetCategoryTickIntervals(snapshot, layout),
                    fractions: barChart || IsScatterChart(snapshot.ChartType) || layout.HorizontalAxisMinorTickMark == OfficeChartAxisTickMark.None ? null
                        : GetDateTickFractions(snapshot, layout, numericPlotWidth, horizontalBars: false, minor: true));
            }
        }

        if (showVerticalAxis) {
            AddShape(drawing, OfficeShape.Line(0D, 0D, 0D, plotHeight), verticalAxisX, plotTop, null, verticalAxisColor, verticalAxisLineWidth, verticalAxisLineDashStyle);
            if (barChart) {
                AddVerticalAxisMajorTickMarks(
                    drawing,
                    verticalAxisX,
                    plotTop,
                    plotHeight,
                    nested ? OfficeChartAxisTickMark.None : layout.VerticalAxisMajorTickMark,
                    verticalAxisColor,
                    verticalAxisLineWidth,
                    GetCategoryTickIntervals(snapshot, layout),
                    GetDateTickFractions(snapshot, layout, plotHeight, horizontalBars: true));
            } else {
                AddVerticalValueAxisMajorTickMarks(
                    drawing,
                    verticalAxisX,
                    numericPlotTop,
                    numericPlotHeight,
                    axisRange,
                    valueAxisMajorTicks,
                    layout.VerticalAxisMajorTickMark,
                    verticalAxisColor,
                    verticalAxisLineWidth);
            }

            if (!barChart && valueAxisMinorTicks.Count > 0) {
                AddVerticalValueAxisMinorTickMarks(
                    drawing,
                    verticalAxisX,
                    numericPlotTop,
                    numericPlotHeight,
                    axisRange,
                    valueAxisMinorTicks,
                    layout.VerticalAxisMinorTickMark,
                    verticalAxisColor,
                    verticalAxisLineWidth);
            } else {
                AddVerticalAxisMinorTickMarks(
                    drawing,
                    verticalAxisX,
                    plotTop,
                    plotHeight,
                    layout.VerticalAxisMinorTickMark,
                    verticalAxisColor,
                    verticalAxisLineWidth,
                    barChart ? GetCategoryTickIntervals(snapshot, layout) : 4,
                    barChart && layout.VerticalAxisMinorTickMark != OfficeChartAxisTickMark.None ? GetDateTickFractions(snapshot, layout, plotHeight, horizontalBars: true, minor: true) : null);
            }
        }

        if (hasSecondaryAxis && (secondaryLook != null ? !secondaryLook.Deleted && secondaryLook.Line.Color.A > 0 : barChart ? showHorizontalAxis : showVerticalAxis)) {
            if (barChart) {
                AddHorizontalSecondaryValueAxis(drawing, secondaryAxis, plotLeft, plotTop, plotWidth,
                    secondaryStyle, layout);
            } else {
                AddSecondaryValueAxis(drawing, secondaryAxis, plotLeft + plotWidth, plotTop, plotHeight,
                    secondaryStyle, layout);
            }
        }

        int seriesStart = drawing.Elements.Count;
        if (HasMixedCartesianSeriesKinds(snapshot) || hasSecondaryAxis) {
            AddMixedCartesianSeries(drawing, snapshot, axisRange, secondaryAxisRange, hasSecondaryAxis,
                plotLeft, plotTop, plotWidth, plotHeight,
                numericPlotLeft, numericPlotTop, numericPlotWidth, numericPlotHeight,
                style, layout, maximumBubbleDiameter);
        } else if (IsAreaChart(snapshot.ChartType)) {
            // Series draw against the same resolved scale as the axis labels and gridlines.
            AddAreaSeries(drawing, snapshot, plotLeft, plotTop, plotWidth, plotHeight, style, layout, axisRange);
        } else if (IsScatterChart(snapshot.ChartType)) {
            AddScatterSeries(drawing, snapshot, numericPlotLeft, numericPlotTop,
                numericPlotWidth, numericPlotHeight,
                new ChartPlotBounds(plotLeft, plotTop, plotWidth, plotHeight), style, layout,
                axisRange, maximumBubbleDiameterOverride: maximumBubbleDiameter, pointRendered: pointRendered);
        } else if (IsLineChart(snapshot.ChartType)) {
            AddLineSeries(drawing, snapshot, plotLeft, plotTop, plotWidth, plotHeight, style, layout, axisRange);
        } else {
            AddBarSeries(drawing, snapshot, plotLeft, plotTop, plotWidth, plotHeight, style, layout, axisRange,
                pointRendered: pointRendered);
        }

        MoveShadowsBelow(drawing, seriesStart, new ChartPlotBounds(plotLeft, plotTop, plotWidth, plotHeight));
        AddTrendlines(drawing, snapshot, axisRange, secondaryAxisRange, hasSecondaryAxis,
            numericPlotLeft, numericPlotTop, numericPlotWidth, numericPlotHeight, style, layout);

        if (barChart) {
            if (layout.ShowCategoryAxis && layout.ShowCategoryAxisLabels && layout.PlotDetails?.DateSlots != null) {
                AddVerticalDateLabels(drawing, snapshot, plotTop, plotHeight,
                    verticalAxisLabelsHigh ? axisLabelRight : axisLabelLeft,
                    verticalAxisLabelsHigh ? axisLabelRightWidth : axisLabelWidth,
                    verticalAxisLabelsHigh ? OfficeAlignment.Left : OfficeAlignment.Right, style, layout);
            } else if (layout.ShowCategoryAxis && layout.ShowCategoryAxisLabels) {
                if (GetVerticalLevelBand(snapshot, layout) > 0D)
                    AddVerticalCategoryLevels(drawing, snapshot, verticalAxisLabelsHigh ? plotLeft + plotWidth : plotLeft,
                        verticalAxisLabelsHigh ? axisLabelRight + axisLabelRightWidth - plotLeft - plotWidth : plotLeft - axisLabelLeft, plotTop, plotHeight,
                        verticalAxisColor, verticalAxisLineWidth, verticalAxisLineDashStyle, style, layout, verticalAxisLabelsHigh);
                AddHorizontalCategoryAxisLabels(
                    drawing,
                    snapshot.Data.Categories,
                    plotTop,
                    plotHeight,
                    verticalAxisLabelsHigh ? axisLabelRight : axisLabelLeft,
                    verticalAxisLabelsHigh ? axisLabelRightWidth : axisLabelWidth,
                    verticalAxisLabelsHigh ? OfficeAlignment.Left : OfficeAlignment.Right,
                    style,
                    layout,
                    UsesTickMarkCategoryPoints(snapshot, layout),
                    GetCategoryLevels(snapshot, layout) is { Joined: true } joinedLevels ? joinedLevels : null);
            }

            if (layout.ShowValueAxis && layout.ShowValueAxisLabels) {
                AddHorizontalValueAxisLabels(
                    drawing,
                    axisRange,
                    plotLeft,
                    horizontalAxisLabelsHigh ? plotTop - 13D - extraHighLabelHeight : horizontalAxisLabelBaseY + 4D,
                    plotWidth,
                    horizontalValueAxisLabelWidth,
                    horizontalAxisLabelsHigh,
                    style,
                    layout,
                    valueAxisUsesPercentDefaults);
            }
            if (showSecondaryLabels) {
                AddHorizontalSecondaryValueAxisLabels(drawing, secondaryAxis, plotLeft, secondaryLabelsLow ? plotBottomY + 17D + units.PrimaryBelow : plotTop - 13D - extraSecondaryLabelHeight,
                    plotWidth, secondaryStyle, secondaryLabelsLow);
            }
            AddAxisTitles(drawing, layout.ShowCategoryAxis ? layout.CategoryAxisTitle : null, layout.ShowValueAxis ? layout.ValueAxisTitle : null, plotLeft, plotTop, plotBottomY + labelBandBelow, plotWidth, plotHeight, style, layout, verticalAxisTitleLeft);
        } else {
            if (layout.ShowValueAxis && layout.ShowValueAxisLabels) {
                AddValueAxisLabels(
                    drawing,
                    axisRange,
                    numericPlotTop,
                    numericPlotHeight,
                    verticalAxisLabelsHigh ? axisLabelRight : axisLabelLeft,
                    verticalAxisLabelsHigh ? axisLabelRightWidth : axisLabelWidth,
                    verticalAxisLabelsHigh ? OfficeAlignment.Left : OfficeAlignment.Right,
                    style,
                    layout,
                    valueAxisUsesPercentDefaults);
            }

            if (showSecondaryLabels) {
                AddSecondaryValueAxisLabels(drawing, secondaryAxis, plotTop, plotHeight,
                    secondaryLabelsLow ? plotLeft - 6D - verticalAxisLabelBandWidth - primaryUnitLeft - 4D - secondaryAxisLabelBandWidth : axisLabelRight,
                    secondaryLabelsLow ? secondaryAxisLabelBandWidth : axisLabelRightWidth, secondaryStyle, secondaryLabelsLow);
            }

            if (layout.ShowCategoryAxis && layout.ShowCategoryAxisLabels && !replacesCategoryLabels) {
                if (IsScatterChart(snapshot.ChartType)) {
                    IReadOnlyList<double> sharedXValues = GetScatterXValues(snapshot.Data.Categories);
                    List<OfficeSeries> scatterSeries = GetRenderableScatterSeries(snapshot).Select(item => item.Series).ToList();
                    ValueRange scatterXRange = ApplyValueAxisScale(GetScatterPointRanges(scatterSeries, sharedXValues).XRange, layout, horizontal: true);
                    AddHorizontalValueAxisLabels(
                        drawing,
                        scatterXRange,
                        numericPlotLeft,
                        horizontalAxisLabelsHigh ? plotTop - 13D : horizontalAxisLabelBaseY + 4D,
                        numericPlotWidth,
                        horizontalValueAxisLabelWidth,
                        horizontalAxisLabelsHigh,
                        style,
                        layout,
                        percentDefault: false);
                } else if (layout.PlotDetails?.DateSlots != null) {
                    AddDateLabels(drawing, snapshot, plotLeft, plotWidth, horizontalAxisLabelBaseY + 7D, plotTop, horizontalAxisLabelsHigh, style, layout);
                } else if (GetCategoryLevels(snapshot, layout) is { Joined: false }) {
                    AddCategoryLevels(drawing, snapshot, plotLeft, plotWidth, horizontalAxisLabelsHigh ? plotTop : plotBottomY, horizontalAxisColor,
                        horizontalAxisLineWidth, horizontalAxisLineDashStyle, style, layout, horizontalAxisLabelsHigh);
                } else if (CreateNameLayout(snapshot, layout, plotWidth) is { } names) {
                    AddNames(drawing, snapshot, names, plotLeft, plotWidth, horizontalAxisLabelBaseY + 7D, plotTop, horizontalAxisLabelsHigh, style, layout);
                } else {
                    double labelY = horizontalAxisLabelsHigh ? plotTop - 13D : horizontalAxisLabelBaseY + 7D;
                    Dictionary<int, int>? following = GetCategoryLevels(snapshot, layout) == null ? null
                        : AddJoinedCategoryLevels(drawing, snapshot, plotLeft, plotWidth, labelY, style, layout, horizontalAxisLabelsHigh);
                    AddCategoryAxisLabels(
                        drawing,
                        snapshot.Data.Categories,
                        plotLeft,
                        labelY,
                        plotWidth,
                        style,
                        layout,
                        UsesTickMarkCategoryPoints(snapshot, layout),
                        following != null && horizontalAxisLabelsHigh
                            ? category => following.TryGetValue(category, out int names) ? names * GetLabelLineHeight(layout) : 0D : null);
                }
            }

            AddAxisTitles(drawing, layout.ShowValueAxis ? layout.ValueAxisTitle : null, layout.ShowCategoryAxis ? layout.CategoryAxisTitle : null, plotLeft, plotTop, plotBottomY + labelBandBelow, plotWidth, plotHeight, style, layout, verticalAxisTitleLeft);
        }

        // Where the labels of each axis end toward the plot, or beyond them.
        double labelsAbove = showHorizontalAxisLabels && horizontalAxisLabelsHigh ? plotTop - 13D - extraHighLabelHeight : plotTop;
        double labelsBelow = (horizontalAxisLabelsAtAxis ? horizontalAxisY : plotBottomY) + 4D +
            (showHorizontalAxisLabels ? GetAxisLabelBoxHeight(WithValueAxisText(layout, horizontal: true)) : 0D);
        units.Draw(drawing, style, plotTop, plotLeft + plotWidth,
            verticalAxisLabelsHigh ? axisLabelRight : verticalAxisLabelsAtAxis ? verticalAxisX - 6D : plotLeft - 6D,
            secondaryLabelsLow ? plotLeft - 6D - verticalAxisLabelBandWidth - primaryUnitLeft - 4D : axisLabelRight,
            labelsAbove, labelsBelow, showSecondaryLabels ? plotTop - 13D - extraSecondaryLabelHeight : plotTop,
            plotBottomY + 17D + units.PrimaryBelow + (showSecondaryLabels ? 13D + extraSecondaryLabelHeight : 0D));

        return Finish();

        // The table, the legend and a title over the plot.
        OfficeDrawing Finish() {
            if (layout.PlotDetails?.DataTable != null && !IsScatterChart(snapshot.ChartType)) {
                double tableHeight = CreateDataTable(snapshot, layout, tableWidth).Height;
                AddDataTable(drawing, snapshot, storedData, tableLeft, tableWidth,
                    replacesCategoryLabels ? plotBottomY + tableOffset : plotBottomY + labelBandBelow + PlainLabelBand - tableHeight, style, layout);
            }

            if (hasSecondaryAxisTitle)
                AddSecondaryAxisTitle(drawing, layout.SecondaryValueAxis!.Title!, plotLeft, plotTop, plotWidth,
                    plotHeight, plotLeft + plotWidth + 4D + (secondaryAxisLabelBandWidth > 0D ? secondaryAxisLabelBandWidth + 8D : 0D) + unitsRight,
                    barChart, units.Above, contentTop + topLegendHeight, style, layout);

            if (layout.LegendLayout is OfficeChartManualLayout legendLayout) {
                AddPlacedSeriesLegend(drawing, legendSeries, legendLayout, width, height, contentTop, topLegendHeight, bottomLegendHeight,
                    legendWidth, plotTop, plotHeight, style, layout, snapshot.ChartType);
            } else if (layout.OverlayLegend) {
                AddOverlaySeriesLegend(drawing, legendSeries, plotLeft, plotTop, plotWidth, plotHeight, style, layout, snapshot.ChartType);
            } else {
                AddSeriesLegend(
                    drawing,
                    legendSeries,
                    leftLegend ? 6D : width - legendWidth + 6D,
                    plotTop,
                    Math.Max(0D, legendWidth - 12D),
                    plotHeight,
                    style,
                    layout,
                    snapshot.ChartType);
            }

            if (!layout.OverlayLegend && bottomLegendHeight > 0D && layout.LegendLayout == null) {
                AddSeriesLegendBand(drawing, legendSeries, 8D, height - bottomLegendHeight + 2D, Math.Max(1D, width - 16D), style, layout, snapshot.ChartType);
            }

            drawOverlayTitle?.Invoke();
            return drawing;
        }
    }

    /// <summary>
    /// Gets the default premium chart palette color for the zero-based series or slice index.
    /// </summary>
    internal static OfficeColor GetSeriesColor(int index) {
        return OfficeChartStyle.Default.GetSeriesColor(index);
    }

    private static OfficeColor GetSeriesColor(OfficeChartStyle style, int index) => style.GetSeriesColor(index);

    private static void AddVerticalGridLines(
        OfficeDrawing drawing,
        double plotLeft,
        double plotTop,
        double plotWidth,
        double plotHeight,
        int divisions,
        int startIndex,
        int step,
        OfficeColor color,
        double lineWidth,
        OfficeStrokeDashStyle dashStyle) {
        for (int i = startIndex; i < divisions; i += step) {
            double x = plotLeft + plotWidth * i / divisions;
            AddShape(drawing, OfficeShape.Line(0D, 0D, 0D, plotHeight), x, plotTop, null, color, lineWidth, dashStyle);
        }
    }

    private static void AddHorizontalGridLines(
        OfficeDrawing drawing,
        double plotLeft,
        double plotTop,
        double plotWidth,
        double plotHeight,
        int divisions,
        int startIndex,
        int step,
        OfficeColor color,
        double lineWidth,
        OfficeStrokeDashStyle dashStyle) {
        for (int i = startIndex; i < divisions; i += step) {
            double y = plotTop + plotHeight * i / divisions;
            AddShape(drawing, OfficeShape.Line(0D, 0D, plotWidth, 0D), plotLeft, y, null, color, lineWidth, dashStyle);
        }
    }

    private static void AddVerticalValueGridLines(
        OfficeDrawing drawing,
        double plotLeft,
        double plotTop,
        double plotWidth,
        double plotHeight,
        ValueRange range,
        IReadOnlyList<double> ticks,
        OfficeColor color,
        double lineWidth,
        OfficeStrokeDashStyle dashStyle, bool atStart = false) {
        foreach (double tick in ticks) {
            if (tick < range.Min || tick == range.Min && !atStart || tick > range.Max) {
                continue;
            }

            double x = ToPlotX(tick, range.Min, range.Max, plotLeft, plotWidth);
            AddShape(drawing, OfficeShape.Line(0D, 0D, 0D, plotHeight), x, plotTop, null, color, lineWidth, dashStyle);
        }
    }

    private static void AddHorizontalValueGridLines(
        OfficeDrawing drawing,
        double plotLeft,
        double plotTop,
        double plotWidth,
        double plotHeight,
        ValueRange range,
        IReadOnlyList<double> ticks,
        OfficeColor color,
        double lineWidth,
        OfficeStrokeDashStyle dashStyle, bool atStart = false) {
        for (int i = ticks.Count - 1; i >= 0; i--) {
            double tick = ticks[i];
            if (tick < range.Min || tick == range.Min && !atStart || tick > range.Max) {
                continue;
            }

            double y = ToPlotY(tick, range.Min, range.Max, plotTop, plotHeight);
            AddShape(drawing, OfficeShape.Line(0D, 0D, plotWidth, 0D), plotLeft, y, null, color, lineWidth, dashStyle);
        }
    }

    private const double MinimumTickMarkDistance = 4D;

    // Category tick marks stand between categories, or on them when the points sit on tick marks.
    private static int GetCategoryTickIntervals(OfficeChartSnapshot snapshot, OfficeChartLayout layout) {
        return layout.PlotDetails == null || snapshot.Data.Categories.Count == 0 ? 4 : GetCategoryIntervals(snapshot, layout);
    }

    private static void AddHorizontalAxisMajorTickMarks(
        OfficeDrawing drawing,
        double plotLeft,
        double axisY,
        double plotWidth,
        OfficeChartAxisTickMark tickMark,
        OfficeColor color,
        double lineWidth,
        bool positiveOutside = true, int intervals = 4, IReadOnlyList<double>? fractions = null) {
        if (tickMark == OfficeChartAxisTickMark.None) {
            return;
        }

        (double start, double end) = GetAxisTickMarkOffsets(tickMark, positiveOutside);
        if (fractions != null) {
            foreach (double fraction in fractions)
                AddShape(drawing, OfficeShape.Line(0D, start, 0D, end), plotLeft + plotWidth * fraction, axisY + Math.Min(start, end), null, color, lineWidth, OfficeStrokeDashStyle.Solid);
            return;
        }
        // Marks closer than a few points would run together.
        int stride = (int)Math.Max(1D, Math.Ceiling(MinimumTickMarkDistance * intervals / plotWidth));
        for (int i = 0; i <= intervals; i += stride) {
            double x = plotLeft + plotWidth * i / intervals;
            AddShape(drawing, OfficeShape.Line(0D, start, 0D, end), x, axisY + Math.Min(start, end), null, color, lineWidth, OfficeStrokeDashStyle.Solid);
        }
    }

    private static void AddHorizontalValueAxisMajorTickMarks(
        OfficeDrawing drawing,
        double plotLeft,
        double axisY,
        double plotWidth,
        ValueRange range,
        IReadOnlyList<double> ticks,
        OfficeChartAxisTickMark tickMark,
        OfficeColor color,
        double lineWidth,
        bool positiveOutside = true) {
        if (tickMark == OfficeChartAxisTickMark.None) {
            return;
        }

        (double start, double end) = GetAxisTickMarkOffsets(tickMark, positiveOutside);
        foreach (double tick in ticks) {
            double x = ToPlotX(tick, range.Min, range.Max, plotLeft, plotWidth);
            AddShape(drawing, OfficeShape.Line(0D, start, 0D, end), x, axisY + Math.Min(start, end), null, color, lineWidth, OfficeStrokeDashStyle.Solid);
        }
    }

    private static void AddHorizontalAxisMinorTickMarks(
        OfficeDrawing drawing,
        double plotLeft,
        double axisY,
        double plotWidth,
        OfficeChartAxisTickMark tickMark,
        OfficeColor color,
        double lineWidth,
        bool positiveOutside = true,
        int intervals = 4, IReadOnlyList<double>? fractions = null) {
        // The steps of a date axis may be far apart although its days are not.
        if (tickMark == OfficeChartAxisTickMark.None || MinimumTickMarkDistance * (fractions?.Count - 1 ?? intervals) > plotWidth) {
            return;
        }
        fractions ??= Enumerable.Range(0, intervals).Select(index => (index + 0.5D) / intervals).ToArray();

        (double start, double end) = GetAxisTickMarkOffsets(tickMark, positiveOutside);
        foreach (double fraction in fractions) {
            double x = plotLeft + plotWidth * fraction;
            AddShape(
                drawing,
                OfficeShape.Line(0D, start, 0D, end),
                x,
                axisY + Math.Min(start, end),
                null,
                color,
                Math.Max(0.5D, lineWidth * 0.8D),
                OfficeStrokeDashStyle.Solid);
        }
    }

    private static void AddHorizontalValueAxisMinorTickMarks(
        OfficeDrawing drawing,
        double plotLeft,
        double axisY,
        double plotWidth,
        ValueRange range,
        IReadOnlyList<double> ticks,
        OfficeChartAxisTickMark tickMark,
        OfficeColor color,
        double lineWidth,
        bool positiveOutside = true) {
        if (tickMark == OfficeChartAxisTickMark.None) {
            return;
        }

        (double start, double end) = GetAxisTickMarkOffsets(tickMark, positiveOutside);
        double minorLineWidth = Math.Max(0.5D, lineWidth * 0.8D);
        foreach (double tick in ticks) {
            double x = ToPlotX(tick, range.Min, range.Max, plotLeft, plotWidth);
            AddShape(drawing, OfficeShape.Line(0D, start, 0D, end), x, axisY + Math.Min(start, end), null, color, minorLineWidth, OfficeStrokeDashStyle.Solid);
        }
    }

    private static void AddVerticalAxisMajorTickMarks(
        OfficeDrawing drawing,
        double axisX,
        double plotTop,
        double plotHeight,
        OfficeChartAxisTickMark tickMark,
        OfficeColor color,
        double lineWidth, int intervals = 4, IReadOnlyList<double>? fractions = null) {
        if (tickMark == OfficeChartAxisTickMark.None) {
            return;
        }

        (double start, double end) = GetAxisTickMarkOffsets(tickMark, positiveOutside: false);
        if (fractions != null) {
            foreach (double fraction in fractions)
                AddShape(drawing, OfficeShape.Line(start, 0D, end, 0D), axisX + Math.Min(start, end), plotTop + plotHeight * fraction, null, color, lineWidth, OfficeStrokeDashStyle.Solid);
            return;
        }
        int stride = (int)Math.Max(1D, Math.Ceiling(MinimumTickMarkDistance * intervals / plotHeight));
        for (int i = 0; i <= intervals; i += stride) {
            double y = plotTop + plotHeight * i / intervals;
            AddShape(drawing, OfficeShape.Line(start, 0D, end, 0D), axisX + Math.Min(start, end), y, null, color, lineWidth, OfficeStrokeDashStyle.Solid);
        }
    }

    private static void AddVerticalValueAxisMajorTickMarks(
        OfficeDrawing drawing,
        double axisX,
        double plotTop,
        double plotHeight,
        ValueRange range,
        IReadOnlyList<double> ticks,
        OfficeChartAxisTickMark tickMark,
        OfficeColor color,
        double lineWidth,
        bool positiveOutside = false) {
        if (tickMark == OfficeChartAxisTickMark.None) {
            return;
        }

        (double start, double end) = GetAxisTickMarkOffsets(tickMark, positiveOutside);
        for (int i = ticks.Count - 1; i >= 0; i--) {
            double tick = ticks[i];
            double y = ToPlotY(tick, range.Min, range.Max, plotTop, plotHeight);
            AddShape(drawing, OfficeShape.Line(start, 0D, end, 0D), axisX + Math.Min(start, end), y, null, color, lineWidth, OfficeStrokeDashStyle.Solid);
        }
    }

    private static void AddVerticalValueAxisMinorTickMarks(
        OfficeDrawing drawing,
        double axisX,
        double plotTop,
        double plotHeight,
        ValueRange range,
        IReadOnlyList<double> ticks,
        OfficeChartAxisTickMark tickMark,
        OfficeColor color,
        double lineWidth,
        bool positiveOutside = false) {
        if (tickMark == OfficeChartAxisTickMark.None) {
            return;
        }

        (double start, double end) = GetAxisTickMarkOffsets(tickMark, positiveOutside);
        double minorLineWidth = Math.Max(0.5D, lineWidth * 0.8D);
        for (int i = ticks.Count - 1; i >= 0; i--) {
            double tick = ticks[i];
            double y = ToPlotY(tick, range.Min, range.Max, plotTop, plotHeight);
            AddShape(drawing, OfficeShape.Line(start, 0D, end, 0D), axisX + Math.Min(start, end), y, null, color, minorLineWidth, OfficeStrokeDashStyle.Solid);
        }
    }

    private static void AddVerticalAxisMinorTickMarks(
        OfficeDrawing drawing,
        double axisX,
        double plotTop,
        double plotHeight,
        OfficeChartAxisTickMark tickMark,
        OfficeColor color,
        double lineWidth,
        int intervals = 4, IReadOnlyList<double>? fractions = null) {
        // The steps of a date axis may be far apart although its days are not.
        if (tickMark == OfficeChartAxisTickMark.None || MinimumTickMarkDistance * (fractions?.Count - 1 ?? intervals) > plotHeight) {
            return;
        }
        fractions ??= Enumerable.Range(0, intervals).Select(index => (index + 0.5D) / intervals).ToArray();

        (double start, double end) = GetAxisTickMarkOffsets(tickMark, positiveOutside: false);
        foreach (double fraction in fractions) {
            double y = plotTop + plotHeight * fraction;
            AddShape(
                drawing,
                OfficeShape.Line(start, 0D, end, 0D),
                axisX + Math.Min(start, end),
                y,
                null,
                color,
                Math.Max(0.5D, lineWidth * 0.8D),
                OfficeStrokeDashStyle.Solid);
        }
    }

    private static (double Start, double End) GetAxisTickMarkOffsets(OfficeChartAxisTickMark tickMark, bool positiveOutside) {
        const double tickLength = 4D;
        double outside = positiveOutside ? tickLength : -tickLength;
        double inside = -outside;
        return tickMark switch {
            OfficeChartAxisTickMark.Inside => (0D, inside),
            OfficeChartAxisTickMark.Outside => (0D, outside),
            OfficeChartAxisTickMark.Cross => (-tickLength / 2D, tickLength / 2D),
            _ => (0D, 0D)
        };
    }

    private static OfficeColor GetSeriesColor(OfficeChartStyle style, IReadOnlyList<OfficeSeries> series, int index) {
        if (index >= 0 && index < series.Count && series[index].Color.HasValue) {
            return series[index].Color!.Value;
        }

        return GetSeriesColor(style, index);
    }

    private static OfficeColor GetPointColor(OfficeChartStyle style, IReadOnlyList<OfficeColor?>? pointColors, int index) {
        if (pointColors != null && index >= 0 && index < pointColors.Count && pointColors[index].HasValue) {
            return pointColors[index]!.Value;
        }

        return GetSeriesColor(style, index);
    }

    private static OfficeColor GetPointColor(IReadOnlyList<OfficeColor?>? pointColors, int index, OfficeColor fallbackColor) {
        if (pointColors != null && index >= 0 && index < pointColors.Count && pointColors[index].HasValue) {
            return pointColors[index]!.Value;
        }

        return fallbackColor;
    }

    private static OfficeColor GetPointColor(OfficeChartStyle style, OfficeSeries series, int index) {
        OfficeColor fallbackColor = series.Color ?? GetPointColor(style, (IReadOnlyList<OfficeColor?>?)null, index);
        return GetPointStyle(series, index)?.FillColor ?? GetPointColor(series.PointColors, index, fallbackColor);
    }

    private static double GetSeriesStrokeWidth(OfficeSeries series, double fallbackWidth) =>
        series.SeriesStyle?.OutlineWidth?.ToPoints() ?? (series.StrokeWidth.HasValue ? Math.Max(0.1D, series.StrokeWidth.Value.ToPoints()) :
            series.LineDetails?.AutomaticWidth ?? fallbackWidth);

    private static OfficeStrokeDashStyle GetSeriesStrokeDashStyle(OfficeSeries series) =>
        series.StrokeDashStyle ?? OfficeStrokeDashStyle.Solid;

    private static double GetMarkerDiameter(OfficeSeries series, double fallbackDiameter) =>
        series.MarkerSize.HasValue ? Math.Max(1D, series.MarkerSize.Value.ToPoints()) : fallbackDiameter;

    private static void AddMarker(OfficeDrawing drawing, OfficeSeries series, OfficePoint point, double fallbackDiameter, OfficeColor color, double strokeWidth, OfficeChartPointStyle? pointStyle = null, bool key = false) {
        if (series.LineDetails?.MarkerFill is { } markerFill) pointStyle = OfficeChartPointStyle.Inherit(pointStyle, markerFill);
        if (series.LineDetails is { } details && (details.UnfilledMarkers || details.HideMarkerOutlines))
            pointStyle = OfficeChartPointStyle.Inherit(pointStyle,
                new OfficeChartPointStyle(noFill: details.UnfilledMarkers, showOutline: details.HideMarkerOutlines ? false : null));
        if (series.LineDetails?.MarkerEffects is { } effects && pointStyle?.Effects == null)
            pointStyle = (pointStyle ?? new OfficeChartPointStyle()).WithEffects(effects);
        // A cross, plus or dash consists of its outline alone.
        if (series.LineDetails?.HideMarkerOutlines == true && pointStyle?.ShowOutline == false &&
            series.MarkerShape is OfficeChartMarkerShape.Dash or OfficeChartMarkerShape.Plus or OfficeChartMarkerShape.X) return;
        double diameter = GetMarkerDiameter(series, fallbackDiameter);
        if (series.MarkerShape == OfficeChartMarkerShape.Picture && pointStyle?.Fill is OfficeChartPictureFill { Picture: { } picture }) {
            AddPictureMarker(drawing, point, picture, pointStyle!, key ? diameter : null, series.MarkerOutlineColor, series.MarkerOutlineWidth?.ToPoints() ?? strokeWidth);
            return;
        }
        double left = point.X - diameter / 2D;
        double top = point.Y - diameter / 2D;
        OfficeColor markerStroke = pointStyle?.OutlineColor ?? series.MarkerOutlineColor ?? color;
        // Line-only markers have no area in which to draw a hatch. Use its visible
        // foreground rather than the hatch background for their strokes.
        OfficeColor lineMarkerStroke = pointStyle?.OutlineColor ?? (pointStyle?.Fill as OfficeChartPatternFill)?.Foreground ??
            pointStyle?.FillColor ?? series.MarkerOutlineColor ?? color;
        double markerStrokeWidth = pointStyle?.ShowOutline == false ? 0 : pointStyle?.OutlineWidth?.ToPoints() ?? series.MarkerOutlineWidth?.ToPoints() ?? strokeWidth;
        int start = drawing.Elements.Count;
        if (series.MarkerShape == OfficeChartMarkerShape.Dash) {
            AddShape(drawing, OfficeShape.Line(0D, 0D, diameter, 0D), left, point.Y, null, lineMarkerStroke, markerStrokeWidth);
            AddSeriesShadow(drawing, start, pointStyle);
            return;
        }

        if (series.MarkerShape == OfficeChartMarkerShape.Dot) {
            double dotDiameter = Math.Max(1D, diameter * 0.45D);
            double dotLeft = point.X - dotDiameter / 2D;
            double dotTop = point.Y - dotDiameter / 2D;
            AddStyledPointShape(drawing, OfficeShape.Ellipse(dotDiameter, dotDiameter), dotLeft, dotTop, color, pointStyle, markerStroke, markerStrokeWidth);
            return;
        }

        if (series.MarkerShape == OfficeChartMarkerShape.Plus) {
            AddShape(drawing, OfficeShape.Line(0D, 0D, diameter, 0D), left, point.Y, null, lineMarkerStroke, markerStrokeWidth);
            AddShape(drawing, OfficeShape.Line(0D, 0D, 0D, diameter), point.X, top, null, lineMarkerStroke, markerStrokeWidth);
            AddSeriesShadow(drawing, start, pointStyle);
            return;
        }

        if (series.MarkerShape == OfficeChartMarkerShape.X) {
            AddShape(drawing, OfficeShape.Line(0D, 0D, diameter, diameter), left, top, null, lineMarkerStroke, markerStrokeWidth);
            AddShape(drawing, OfficeShape.Line(0D, diameter, diameter, 0D), left, top, null, lineMarkerStroke, markerStrokeWidth);
            AddSeriesShadow(drawing, start, pointStyle);
            return;
        }

        OfficeShape shape;
        switch (series.MarkerShape.GetValueOrDefault(OfficeChartMarkerShape.Circle)) {
            case OfficeChartMarkerShape.Square:
                shape = OfficeShape.Rectangle(diameter, diameter);
                break;
            case OfficeChartMarkerShape.Diamond:
                shape = OfficeShape.Polygon(
                    new OfficePoint(diameter / 2D, 0D),
                    new OfficePoint(diameter, diameter / 2D),
                    new OfficePoint(diameter / 2D, diameter),
                    new OfficePoint(0D, diameter / 2D));
                break;
            case OfficeChartMarkerShape.Triangle:
                shape = OfficeShape.Polygon(
                    new OfficePoint(diameter / 2D, 0D),
                    new OfficePoint(diameter, diameter),
                    new OfficePoint(0D, diameter));
                break;
            case OfficeChartMarkerShape.Star:
                if (!OfficeShapePresets.TryCreate("star5", diameter, diameter, out OfficeShape? star) || star == null) {
                    shape = OfficeShape.Ellipse(diameter, diameter);
                    break;
                }

                shape = star;
                break;
            default:
                shape = OfficeShape.Ellipse(diameter, diameter);
                break;
        }

        AddStyledPointShape(
            drawing,
            shape,
            left,
            top,
            color,
            pointStyle,
            markerStroke,
            markerStrokeWidth);
    }

    private static IReadOnlyList<OfficeColor?> GetCategoryPointColors(OfficeChartStyle style, OfficeSeries series, int categoryCount) {
        var colors = new OfficeColor?[categoryCount];
        for (int i = 0; i < colors.Length; i++) {
            colors[i] = GetPointColor(style, series, i);
        }

        return colors;
    }

    private static OfficeSeries? GetCategoryLegendSeries(IReadOnlyList<OfficeSeries> series) {
        // A doughnut has one category legend, and its swatches describe the
        // first visible ring even when only an inner ring has overrides.
        return series.Count == 0 ? null : series[0];
    }

    private static void AddBarSeries(OfficeDrawing drawing, OfficeChartSnapshot snapshot, double plotLeft,
        double plotTop, double plotWidth, double plotHeight, OfficeChartStyle style, OfficeChartLayout layout,
        ValueRange? sharedValueAxisRange = null, OfficeChartAxisGroup? axisGroup = null,
        Action<OfficeChartPointPlacement>? pointRendered = null, int? onlySeries = null, OfficeDrawing? labelsAbove = null) {
        IReadOnlyList<string> categories = snapshot.Data.Categories;
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        if (categories.Count == 0 || series.Count == 0) {
            return;
        }

        var barSeries = new List<(OfficeSeries Series, int SourceIndex)>();
        for (int i = 0; i < series.Count; i++) {
            if (ShouldRenderSeriesAsBarOrColumn(snapshot, series[i]) &&
                (!axisGroup.HasValue || series[i].AxisGroup == axisGroup.Value)) {
                barSeries.Add((series[i], i));
            }
        }

        if (barSeries.Count == 0) {
            return;
        }

        IReadOnlyList<OfficeSeries> barSeriesValues = barSeries.Select(item => item.Series).ToArray();
        var stackedSlots = new Dictionary<OfficeChartType, int>();
        var clusteredSlots = new Dictionary<int, int>();
        var stackedSeriesByKind = new Dictionary<OfficeChartType, List<OfficeSeries>>();
        int slotCount = 0;
        for (int i = 0; i < barSeries.Count; i++) {
            OfficeChartType kind = GetEffectiveSeriesKind(snapshot, barSeries[i].Series);
            if (IsStackedBarOrColumnChart(kind) || IsPercentStackedBarOrColumnChart(kind)) {
                if (!stackedSeriesByKind.TryGetValue(kind, out List<OfficeSeries>? stackGroup)) {
                    stackGroup = new List<OfficeSeries>();
                    stackedSeriesByKind.Add(kind, stackGroup);
                }

                stackGroup.Add(barSeries[i].Series);
                if (!stackedSlots.ContainsKey(kind)) {
                    stackedSlots[kind] = slotCount++;
                }
            } else {
                clusteredSlots[barSeries[i].SourceIndex] = slotCount++;
            }
        }

        var percentStackedTotalsByKind = new Dictionary<OfficeChartType, PercentStackedTotals>();
        foreach (KeyValuePair<OfficeChartType, List<OfficeSeries>> stackGroup in stackedSeriesByKind) {
            if (IsPercentStackedBarOrColumnChart(stackGroup.Key)) {
                percentStackedTotalsByKind.Add(stackGroup.Key, BuildPercentStackedTotals(stackGroup.Value, categories.Count));
            }
        }

        int barSeriesCount = Math.Max(1, slotCount);
        // With OOXML midCat the category axis puts each category on a tick mark: the first and
        // last categories sit on the plot edges and their bars are cut there, as in Office.
        bool onTickMarks = UsesTickMarkCategoryPoints(snapshot, layout);
        int slotIntervals = GetCategoryIntervals(snapshot, layout);
        // The bars of a funnel with several series cover each other, but not the labels.
        bool clipped = onTickMarks || series.Any(item => item.Boxes != null) || layout.PlotDetails?.FitsLabelsInBars == true && series.Count > 1;
        OfficeDrawing barGeometry = clipped ? new OfficeDrawing(drawing.Width, drawing.Height) : drawing;
        var errorBars = new List<Action>();
        var means = new Dictionary<int, OfficePoint?>();
        var meanLines = new List<Action>();
        // Labels go above the clipped bars, which are added last.
        OfficeDrawing barLabels = labelsAbove ?? (clipped ? new OfficeDrawing(drawing.Width, drawing.Height) : drawing);
        double slot = plotWidth / slotIntervals;
        // OOXML gapWidth is the gap between clusters in bar widths and overlap the share of a
        // bar that neighbours cover. A cluster of n bars spans n - (n - 1) * overlap bars.
        (int gap, int overlap) = axisGroup == OfficeChartAxisGroup.Secondary && layout.SecondaryValueAxis?.Look?.Bars is { } own
            ? own : (layout.BarGapWidthPercent, layout.BarOverlapPercent);
        double gapRatio = gap / 100D;
        double overlapRatio = barSeriesCount > 1 ? overlap / 100D : 0D;
        double clusterBars = barSeriesCount - (barSeriesCount - 1) * overlapRatio;
        double barStepRatio = 1D - overlapRatio;
        double barWidth = Math.Max(layout.PlotDetails?.DateSlots == null ? 2D : 0.5D, slot / (clusterBars + gapRatio));
        double groupWidth = barWidth * clusterBars;
        ValueRange horizontalRange;
        ValueRange verticalRange;
        if (sharedValueAxisRange.HasValue) {
            horizontalRange = sharedValueAxisRange.Value;
            verticalRange = sharedValueAxisRange.Value;
        } else {
            ValueRange baseRange = GetBarSeriesRenderRange(snapshot, barSeries, categories.Count);
            horizontalRange = ResolveRenderedBarRange(baseRange, layout, horizontal: true);
            verticalRange = ResolveRenderedBarRange(baseRange, layout, horizontal: false);
        }

        for (int category = 0; category < categories.Count; category++) {
            if (!IsVisibleCategory(category, layout)) continue;
            var positiveBases = new Dictionary<OfficeChartType, double>();
            var negativeBases = new Dictionary<OfficeChartType, double>();
            for (int s = 0; s < barSeries.Count; s++) {
                OfficeSeries currentSeries = barSeries[s].Series;
                int sourceSeriesIndex = barSeries[s].SourceIndex;
                if (onlySeries.HasValue && sourceSeriesIndex != onlySeries.Value) continue;
                OfficeChartType seriesKind = GetEffectiveSeriesKind(snapshot, currentSeries);
                bool seriesStacked = IsStackedBarOrColumnChart(seriesKind) || IsPercentStackedBarOrColumnChart(seriesKind);
                bool seriesPercentStacked = IsPercentStackedBarOrColumnChart(seriesKind);

                if (!TryGetSeriesValue(currentSeries, category, out double value)) {
                    means.Remove(s);
                    continue;
                }

                if (currentSeries.Boxes?[category] is { } box) {
                    ValueRange boxRange = verticalRange;
                    // Boxes beside each other leave a small gap; one alone fills its place.
                    double place = plotLeft + slot * GetCategorySlotIndex(category, categories.Count, layout) + ((onTickMarks ? 0D : slot) - groupWidth) / 2D +
                        barWidth * GetColumnSeriesSlot(clusteredSlots[sourceSeriesIndex], barSeriesCount, layout);
                    OfficeColor boxColor = GetSeriesColor(style, series, sourceSeriesIndex);
                    double boxWidth = barSeriesCount > 1 ? barWidth * BoxShare : barWidth;
                    double ToY(double item) => plotTop + plotHeight * (1D - Math.Max(-1E3D, Math.Min(1E3D, GetUnclampedPlotRatio(item, boxRange.Min, boxRange.Max))));
                    OfficePoint mean = AddBox(barGeometry, box, boxColor, currentSeries.SeriesStyle, place, boxWidth, ToY, out OfficeChartPointPlacement rectangle);
                    AddBoxLabels(barLabels, snapshot, layout, style, categories[category], currentSeries, boxColor, box, place + boxWidth / 2D, boxWidth, ToY,
                        new ChartPlotBounds(plotLeft, plotTop, plotWidth, plotHeight), sourceSeriesIndex, category);
                    pointRendered?.Invoke(new OfficeChartPointPlacement(rectangle.X, rectangle.Y, rectangle.Width, rectangle.Height, currentSeries.Name, categories[category], null, box.Median));
                    if (box.Settings.MeanLine && means.TryGetValue(s, out OfficePoint? last) && last is { } from)
                        meanLines.Add(() => AddBoxLine(barGeometry, from.X, from.Y, mean.X, mean.Y, boxColor, box.Lines));
                    means[s] = mean;
                    continue;
                }

                // A zero is judged by the source value: a 1 on a logarithmic axis plots at 0 but is not empty.
                double sourceValue = GetSourceSeriesValue(currentSeries, category, value);
                // A waterfall marks a change of zero with a thin line.
                bool marksZero = layout.PlotDetails?.Waterfall != null;
                if (sourceValue == 0D && !marksZero && !ShouldShowDataLabel(layout, sourceSeriesIndex, category)) {
                    continue;
                }

                double baseline = 0D;
                double plottedValue = value;
                if (seriesStacked) {
                    if (seriesPercentStacked) {
                        plottedValue = NormalizePercentStackedValue(percentStackedTotalsByKind[seriesKind], category, value);
                    }

                    positiveBases.TryGetValue(seriesKind, out double positiveBase);
                    negativeBases.TryGetValue(seriesKind, out double negativeBase);
                    baseline = currentSeries.StackBases?[category] ?? (plottedValue >= 0D ? positiveBase : negativeBase);
                    if (plottedValue >= 0D) {
                        positiveBases[seriesKind] = positiveBase + plottedValue;
                    } else {
                        negativeBases[seriesKind] = negativeBase + plottedValue;
                    }
                }

                OfficeColor color = GetSeriesColor(style, series, sourceSeriesIndex);
                if (currentSeries.PointColors != null && category < currentSeries.PointColors!.Count && currentSeries.PointColors![category].HasValue) {
                    color = GetPointColor(style, currentSeries.PointColors, category);
                }

                bool horizontal = IsBarChart(snapshot.ChartType);
                ValueRange range = horizontal ? horizontalRange : verticalRange;
                double min = range.Min;
                double max = range.Max;
                // Clustered bars grow from where the category axis crosses the value axis, as in Office.
                if (!seriesStacked) baseline = GetClusteredBarBaseline(layout, horizontal, range);
                // Stacks grow from their running total by the value's sign; clustered bars grow away from the crossing.
                bool growsForward = seriesStacked ? plottedValue >= 0D : plottedValue >= baseline;
                int layoutSlot = seriesStacked
                    ? stackedSlots[seriesKind]
                    : clusteredSlots[sourceSeriesIndex];

                if (horizontal) {
                    double categoryHeight = plotHeight / slotIntervals;
                    double rowHeight = Math.Max(2D, categoryHeight / (clusterBars + gapRatio));
                    int categorySlot = GetHorizontalBarCategorySlotIndex(category, categories.Count, layout);
                    int seriesSlot = GetHorizontalBarSeriesSlot(layoutSlot, barSeriesCount, layout);
                    double y = plotTop + categoryHeight * categorySlot +
                        ((onTickMarks ? 0D : categoryHeight) - rowHeight * clusterBars) / 2D + rowHeight * barStepRatio * seriesSlot;
                    double visibleBaseline = ClampValueToRange(baseline, min, max);
                    double visibleValue = ClampValueToRange(seriesStacked ? baseline + plottedValue : plottedValue, min, max);
                    double x1 = ToPlotX(visibleBaseline, min, max, plotLeft, plotWidth);
                    double x2 = ToPlotX(visibleValue, min, max, plotLeft, plotWidth);
                    double x = Math.Min(x1, x2);
                    double w = Math.Max(1D, Math.Abs(x2 - x1));
                    if (sourceValue != 0D && (value != 0D || x1 != x2)) {
                        AddStyledPointShape(barGeometry, OfficeShape.Rectangle(w, rowHeight), x, y, color, GetPointStyle(currentSeries, category), null, 0.75D,
                            bar: new OfficeChartBarFrame(true, x2 < x1, plotWidth / (max - min)));
                        pointRendered?.Invoke(new OfficeChartPointPlacement(x, y, w, rowHeight, currentSeries.Name,
                            categories[category], null, sourceValue));
                    }
                    if (!seriesPercentStacked && currentSeries.ErrorBars != null) {
                        OfficeSeries errorSeries = currentSeries;
                        int point = category;
                        double barValue = value, offset = seriesStacked ? baseline : 0D, cross = y + rowHeight / 2D, barMin = min, barMax = max;
                        ValueRange barRange = range;
                        errorBars.Add(() => AddPointErrorBars(barGeometry, errorSeries, point, barValue, offset, cross, horizontal: true,
                            item => ToPlotX(item, barMin, barMax, plotLeft, plotWidth), barRange));
                    }

                    if (IsOfficeChart(layout)) AddOfficeBarLabel(barLabels, snapshot, layout, style, categories[category], currentSeries, color,
                        x, y, w, rowHeight, sourceSeriesIndex, category, horizontal: true, growsForward, seriesStacked);
                    else AddHorizontalDataLabel(
                        barLabels,
                        layout,
                        style,
                        categories[category],
                        currentSeries,
                        value,
                        GetDataLabelCategoryTotal(barSeriesValues, category),
                        x,
                        x + w,
                        y,
                        y + rowHeight,
                        sourceSeriesIndex,
                        category,
                        growsForward);
                } else {
                    int categorySlotIndex = GetCategorySlotIndex(category, categories.Count, layout);
                    double x = plotLeft + slot * categorySlotIndex + ((onTickMarks ? 0D : slot) - groupWidth) / 2D + barWidth * barStepRatio * GetColumnSeriesSlot(layoutSlot, barSeriesCount, layout);
                    double visibleBaseline = ClampValueToRange(baseline, min, max);
                    double visibleValue = ClampValueToRange(seriesStacked ? baseline + plottedValue : plottedValue, min, max);
                    double y1 = ToPlotY(visibleBaseline, min, max, plotTop, plotHeight);
                    double y2 = ToPlotY(visibleValue, min, max, plotTop, plotHeight);
                    double y = Math.Min(y1, y2);
                    double h = Math.Max(1D, Math.Abs(y2 - y1));
                    if (marksZero || sourceValue != 0D && (value != 0D || y1 != y2)) {
                        AddStyledPointShape(barGeometry, OfficeShape.Rectangle(barWidth, h), x, y, color, GetPointStyle(currentSeries, category), null, 0.75D,
                            bar: new OfficeChartBarFrame(false, y2 < y1, plotHeight / (max - min)));
                        pointRendered?.Invoke(new OfficeChartPointPlacement(x, y, barWidth, h, currentSeries.Name,
                            categories[category], null, sourceValue));
                    }
                    if (!seriesPercentStacked && currentSeries.ErrorBars != null) {
                        OfficeSeries errorSeries = currentSeries;
                        int point = category;
                        double barValue = value, offset = seriesStacked ? baseline : 0D, cross = x + barWidth / 2D, barMin = min, barMax = max;
                        ValueRange barRange = range;
                        errorBars.Add(() => AddPointErrorBars(barGeometry, errorSeries, point, barValue, offset, cross, horizontal: false,
                            item => ToPlotY(item, barMin, barMax, plotTop, plotHeight), barRange));
                    }

                    if (IsOfficeChart(layout)) AddOfficeBarLabel(barLabels, snapshot, layout, style, categories[category], currentSeries, color,
                        x, y, barWidth, h, sourceSeriesIndex, category, horizontal: false, growsForward, seriesStacked);
                    else AddVerticalDataLabel(
                        barLabels,
                        layout,
                        style,
                        categories[category],
                        currentSeries,
                        value,
                        GetDataLabelCategoryTotal(barSeriesValues, category),
                        x + barWidth / 2D,
                        y,
                        y + h,
                        sourceSeriesIndex,
                        category,
                        growsForward);
                }
            }
        }
        if (layout.PlotDetails?.ForAxisGroup(axisGroup)?.SeriesLines is OfficeChartPointStyle seriesLine) {
            bool horizontal = IsBarChart(snapshot.ChartType);
            ValueRange range = horizontal ? horizontalRange : verticalRange;
            double categorySize = (horizontal ? plotHeight : plotWidth) / slotIntervals;
            double barSize = horizontal ? Math.Max(2D, categorySize / (clusterBars + gapRatio)) : barWidth;
            foreach (KeyValuePair<OfficeChartType, List<OfficeSeries>> stack in stackedSeriesByKind) {
                PercentStackedTotals? totals = percentStackedTotalsByKind.TryGetValue(stack.Key, out PercentStackedTotals stackTotals) ? stackTotals : null;
                int stackSlot = horizontal ? GetHorizontalBarSeriesSlot(stackedSlots[stack.Key], barSeriesCount, layout) : GetColumnSeriesSlot(stackedSlots[stack.Key], barSeriesCount, layout);
                AddSeriesLines(barGeometry, stack.Value, totals, categories.Count, seriesLine, style, layout.PlotDetails.Waterfall, category => {
                    int slotIndex = horizontal ? GetHorizontalBarCategorySlotIndex(category, categories.Count, layout)
                        : GetCategorySlotIndex(category, categories.Count, layout);
                    double start = (horizontal ? plotTop : plotLeft) + categorySize * slotIndex +
                        ((onTickMarks ? 0D : categorySize) - barSize * clusterBars) / 2D + barSize * barStepRatio * stackSlot;
                    return (start, start + barSize);
                }, value => {
                    // Values that far outside leave the plot vertically either way, and stay finite as a position.
                    double ratio = Math.Max(-1E6D, Math.Min(1E6D, GetUnclampedPlotRatio(value, range.Min, range.Max)));
                    return horizontal ? plotLeft + plotWidth * ratio : plotTop + plotHeight * (1D - ratio);
                }, horizontal,
                    new ChartPlotBounds(plotLeft, plotTop, plotWidth, plotHeight));
            }
        }
        // Error bars go over every bar, so a bar stacked above a point does not cover its bar.
        foreach (Action errorBar in errorBars) errorBar();
        foreach (Action meanLine in meanLines) meanLine();
        if (!clipped) return;
        AddClippedPlotGeometry(drawing, barGeometry, new ChartPlotBounds(plotLeft, plotTop, plotWidth, plotHeight));
        if (labelsAbove == null && barLabels.Elements.Count > 0) drawing.AddDrawing(barLabels, 0D, 0D);
    }

    private static ValueRange GetBarSeriesRenderRange(OfficeChartSnapshot snapshot, IReadOnlyList<(OfficeSeries Series, int SourceIndex)> barSeries, int categoryCount) {
        var ranges = new List<ValueRange>();
        var clusteredSeries = new List<OfficeSeries>();
        var stackedGroups = new Dictionary<OfficeChartType, List<OfficeSeries>>();
        for (int i = 0; i < barSeries.Count; i++) {
            OfficeChartType kind = GetEffectiveSeriesKind(snapshot, barSeries[i].Series);
            if (IsStackedBarOrColumnChart(kind) || IsPercentStackedBarOrColumnChart(kind)) {
                if (!stackedGroups.TryGetValue(kind, out List<OfficeSeries>? group)) {
                    group = new List<OfficeSeries>();
                    stackedGroups[kind] = group;
                }

                group.Add(barSeries[i].Series);
            } else {
                clusteredSeries.Add(barSeries[i].Series);
            }
        }

        if (clusteredSeries.Count > 0) {
            ranges.Add(GetBaselineRange(GetFiniteSeriesRange(clusteredSeries), IsOfficeChart(snapshot.Layout)));
        }

        foreach (KeyValuePair<OfficeChartType, List<OfficeSeries>> group in stackedGroups) {
            ranges.Add(IsPercentStackedBarOrColumnChart(group.Key)
                ? GetPercentStackedSeriesRange(group.Value, categoryCount)
                : GetStackedSeriesRange(group.Value, categoryCount, MayLeaveOutZero(snapshot.Layout)));
        }

        if (ranges.Count == 0) {
            return GetCartesianValueRange(snapshot);
        }

        return UnionRanges(ranges);
    }

    private static double ClampValueToRange(double value, double min, double max) =>
        Math.Max(min, Math.Min(max, value));

    private static ValueRange ResolveRenderedBarRange(ValueRange range, OfficeChartLayout layout, bool horizontal) {
        range = ApplyValueAxisScale(range, layout, horizontal);
        bool hasValueAxisScale = IsOfficeChart(layout) || HasValueAxisScale(layout, horizontal);
        double min = hasValueAxisScale ? range.Min : Math.Min(0D, range.Min);
        double max = hasValueAxisScale ? range.Max : Math.Max(0D, range.Max);
        if (max <= min) {
            max = min + 1D;
        }

        return min == range.Min && max == range.Max
            ? range
            : new ValueRange(min, max, range.AutoMajorUnit, range.IsFixed, isResolved: true);
    }

    private static void AddAreaSeries(OfficeDrawing drawing, OfficeChartSnapshot snapshot, double plotLeft,
        double plotTop, double plotWidth, double plotHeight, OfficeChartStyle style, OfficeChartLayout layout,
        ValueRange? sharedValueAxisRange = null, OfficeChartAxisGroup? axisGroup = null) {
        IReadOnlyList<string> categories = snapshot.Data.Categories;
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        List<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)> areaSeries = GetRenderableAreaSeries(snapshot);
        if (axisGroup.HasValue) areaSeries = areaSeries.Where(item =>
            item.Series.AxisGroup == axisGroup.Value).ToList();
        if (categories.Count == 0 || areaSeries.Count == 0) {
            return;
        }

        ValueRange range = sharedValueAxisRange ?? ApplyValueAxisScale(GetAreaSeriesRenderRange(snapshot, areaSeries, categories.Count, layout), layout, horizontal: false);
        bool clipPlot = HasExplicitValueBounds(layout, axisGroup, IsBarChart(snapshot.ChartType));
        var plotBounds = new ChartPlotBounds(plotLeft, plotTop, plotWidth, plotHeight);
        OfficeDrawing geometry = clipPlot ? new OfficeDrawing(drawing.Width, drawing.Height) : drawing;
        // Labels go on top of every area, so a later series' fill never covers an earlier one's labels.
        OfficeDrawing labels = new OfficeDrawing(drawing.Width, drawing.Height);
        var positiveCumulativeByKind = new Dictionary<OfficeChartType, double[]>();
        var negativeCumulativeByKind = new Dictionary<OfficeChartType, double[]>();
        var stackedSeriesByKind = areaSeries
            .Where(item => IsStackedAreaChart(item.Kind) || IsPercentStackedAreaChart(item.Kind))
            .GroupBy(item => item.Kind)
            .ToDictionary(group => group.Key, group => group.Select(item => item.Series).ToList());
        var percentStackedTotalsByKind = stackedSeriesByKind
            .Where(group => IsPercentStackedAreaChart(group.Key))
            .ToDictionary(group => group.Key, group => BuildPercentStackedTotals(group.Value, categories.Count));

        OfficeChartPointStyle? dropLines = layout.PlotDetails?.ForAxisGroup(axisGroup)?.AreaDropLines;
        CategoryValues? plottedValues = dropLines != null
            ? new CategoryValues(categories.Count) : null;
        double crossing = GetAreaBaseline(layout, axisGroup, range);
        // Error bars sit above every area, so they are drawn once all areas are filled.
        var errorBars = new List<Action>();
        foreach ((OfficeSeries currentSeries, int sourceSeriesIndex, OfficeChartType kind) in areaSeries) {
            bool showMarkers = kind == OfficeChartType.Area && layout.ShowMarkers
                && currentSeries.HasExplicitMarkerVisibility && currentSeries.ShowMarkers
                && currentSeries.MarkerShape is { } markerShape && markerShape != OfficeChartMarkerShape.None;
            if (categories.Count == 1 && !showMarkers) continue;
            bool currentStacked = IsStackedAreaChart(kind) || IsPercentStackedAreaChart(kind);
            bool currentPercentStacked = IsPercentStackedAreaChart(kind);
            double[] positiveCumulative = currentStacked ? GetCumulative(positiveCumulativeByKind, kind, categories.Count) : Array.Empty<double>();
            double[] negativeCumulative = currentStacked ? GetCumulative(negativeCumulativeByKind, kind, categories.Count) : Array.Empty<double>();
            OfficeColor color = GetSeriesColor(style, series, sourceSeriesIndex);
            double strokeWidth = GetSeriesStrokeWidth(currentSeries, 1.4D);
            OfficeStrokeDashStyle dashStyle = GetSeriesStrokeDashStyle(currentSeries);
            var topPoints = new List<OfficePoint>(categories.Count);
            var bottomPoints = new List<OfficePoint>(categories.Count);
            var runCategoryIndices = new List<int>(categories.Count);

            foreach (int i in GetCategoryOrder(categories.Count, layout)) {
                if (!TryGetSeriesValue(currentSeries, i, out double value)) {
                    AddDateLimitedAreaRun(geometry, topPoints, bottomPoints, plotLeft, plotWidth, layout, color, strokeWidth, dashStyle, currentSeries.ConnectLine, currentSeries.SeriesStyle,
                        clipPlot ? plotBounds : (ChartPlotBounds?)null, clipPlot ? range : (ValueRange?)null);
                    AddAreaRunDataLabels(labels, snapshot, layout, style, categories, series, sourceSeriesIndex, runCategoryIndices, topPoints, bottomPoints,
                        clipPlot ? plotBounds : (ChartPlotBounds?)null, clipPlot ? range : (ValueRange?)null);
                    topPoints.Clear();
                    bottomPoints.Clear();
                    runCategoryIndices.Clear();
                    continue;
                }

                double rawValue = currentPercentStacked ? NormalizePercentStackedValue(percentStackedTotalsByKind[kind], i, value) : value;
                double baseline = currentStacked
                    ? currentSeries.StackBases?[i] ?? (rawValue >= 0D ? positiveCumulative[i] : negativeCumulative[i])
                    : 0D;
                double topValue = baseline + rawValue;
                if (!currentStacked || currentSeries.StackBases == null && ReferenceEquals(stackedSeriesByKind[kind][0], currentSeries)) baseline = crossing;
                bool visible = IsVisibleCategory(i, layout);
                if (visible) plottedValues?.Add(i, topValue, firstSeries: false);

                double x = GetCartesianCategoryPointX(snapshot, plotLeft, plotWidth, i, categories.Count, layout);
                topPoints.Add(new OfficePoint(x, clipPlot
                    ? topValue
                    : ToPlotY(topValue, range.Min, range.Max, plotTop, plotHeight)));
                bottomPoints.Add(new OfficePoint(x, clipPlot
                    ? baseline
                    : ToPlotY(baseline, range.Min, range.Max, plotTop, plotHeight)));
                runCategoryIndices.Add(i);
                if (visible && showMarkers && (!clipPlot || topValue >= range.Min && topValue <= range.Max)) {
                    var point = new OfficePoint(x, ToPlotY(topValue, range.Min, range.Max, plotTop, plotHeight));
                    var pointColor = GetPointColor(currentSeries.PointColors, i, color);
                    AddMarker(labels, currentSeries, point, 4D, pointColor, 1D, GetPointStyle(currentSeries.PointStyles, i));
                }
                if (visible && !currentPercentStacked && currentSeries.ErrorBars != null) {
                    OfficeSeries barSeries = currentSeries;
                    int point = i;
                    double barValue = value, offset = topValue - value;
                    errorBars.Add(() => AddPointErrorBars(geometry, barSeries, point, barValue, offset, x, horizontal: false,
                        item => ToPlotY(item, range.Min, range.Max, plotTop, plotHeight), range));
                }

                if (currentStacked) {
                    if (rawValue >= 0D) {
                        positiveCumulative[i] += rawValue;
                    } else {
                        negativeCumulative[i] += rawValue;
                    }
                }
            }

            AddDateLimitedAreaRun(geometry, topPoints, bottomPoints, plotLeft, plotWidth, layout, color, strokeWidth, dashStyle, currentSeries.ConnectLine, currentSeries.SeriesStyle,
                clipPlot ? plotBounds : (ChartPlotBounds?)null, clipPlot ? range : (ValueRange?)null);
            AddAreaRunDataLabels(labels, snapshot, layout, style, categories, series, sourceSeriesIndex, runCategoryIndices, topPoints, bottomPoints,
                clipPlot ? plotBounds : (ChartPlotBounds?)null, clipPlot ? range : (ValueRange?)null);
        }
        if (plottedValues != null)
            AddDropLines(geometry, snapshot, dropLines!, plottedValues.Highest, plotLeft, plotTop, plotWidth, plotHeight, range, style, layout);
        foreach (Action draw in errorBars) draw();
        if (clipPlot) AddClippedPlotGeometry(drawing, geometry, labels, plotBounds);
        else drawing.AddDrawing(labels, 0D, 0D);
    }

    private static void AddAreaRunDataLabels(
        OfficeDrawing drawing,
        OfficeChartSnapshot snapshot,
        OfficeChartLayout layout,
        OfficeChartStyle style,
        IReadOnlyList<string> categories,
        IReadOnlyList<OfficeSeries> series,
        int seriesIndex,
        IReadOnlyList<int> categoryIndices,
        IReadOnlyList<OfficePoint> topPoints,
        IReadOnlyList<OfficePoint> bottomPoints,
        ChartPlotBounds? plotBounds = null, ValueRange? valueRange = null) {
        if (categoryIndices.Count != topPoints.Count) {
            return;
        }

        OfficeSeries currentSeries = series[seriesIndex];
        for (int i = 0; i < categoryIndices.Count; i++) {
            if (!IsVisibleCategory(categoryIndices[i], layout)) continue;
            if (valueRange.HasValue && (topPoints[i].Y < valueRange.Value.Min ||
                topPoints[i].Y > valueRange.Value.Max)) continue;
            OfficePoint point = plotBounds.HasValue && valueRange.HasValue
                ? new OfficePoint(topPoints[i].X, ToPlotY(topPoints[i].Y,
                    valueRange.Value.Min, valueRange.Value.Max, plotBounds.Value.Top, plotBounds.Value.Height))
                : topPoints[i];
            int categoryIndex = categoryIndices[i];
            if (IsOfficeChart(layout)) {
                double baseY = plotBounds.HasValue && valueRange.HasValue
                    ? ToPlotY(ClampValueToRange(bottomPoints[i].Y, valueRange.Value.Min, valueRange.Value.Max), valueRange.Value.Min, valueRange.Value.Max,
                        plotBounds.Value.Top, plotBounds.Value.Height)
                    : bottomPoints[i].Y;
                AddOfficeAreaLabel(drawing, snapshot, layout, style, categories[categoryIndex], currentSeries, GetSeriesColor(style, series, seriesIndex),
                    point, baseY, seriesIndex, categoryIndex);
                continue;
            }
            AddPointDataLabel(
                drawing,
                layout,
                style,
                categories[categoryIndex],
                currentSeries,
                currentSeries.Values[categoryIndex],
                GetDataLabelCategoryTotal(series, categoryIndex),
                point.X,
                point.Y,
                seriesIndex,
                categoryIndex);
        }
    }

    // High-low lines join the highest and lowest value of all line series in each category,
    // as stock charts draw them beneath the series markers.
    private static void AddHighLowLines(OfficeDrawing drawing, OfficeChartSnapshot snapshot,
        IReadOnlyList<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)> lineSeries,
        double plotLeft, double plotTop, double plotWidth, double plotHeight, ValueRange range,
        OfficeChartStyle style, OfficeChartLayout layout) {
        int categoryCount = snapshot.Data.Categories.Count;
        for (int i = 0; i < categoryCount; i++) {
            if (!IsVisibleCategory(i, layout)) continue;
            double low = double.PositiveInfinity, high = double.NegativeInfinity;
            foreach ((OfficeSeries series, _, _) in lineSeries) {
                if (!TryGetSeriesValue(series, i, out double value)) continue;
                low = Math.Min(low, value);
                high = Math.Max(high, value);
            }
            if (double.IsInfinity(low) || high <= low) continue;
            double x = GetCartesianCategoryPointX(snapshot, plotLeft, plotWidth, i, categoryCount, layout);
            double top = ToPlotY(ClampValueToRange(high, range.Min, range.Max), range.Min, range.Max, plotTop, plotHeight);
            double bottom = ToPlotY(ClampValueToRange(low, range.Min, range.Max), range.Min, range.Max, plotTop, plotHeight);
            if (bottom - top <= 0D) continue;
            AddShape(drawing, OfficeShape.Line(0D, 0D, 0D, bottom - top), x, top, null,
                layout.HighLowLineColor ?? style.TextColor, layout.HighLowLineWidth?.ToPoints() ?? 0.75D);
        }
    }


    private static ValueRange GetLineSeriesRenderRange(OfficeChartSnapshot snapshot, IReadOnlyList<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)> lineSeries, int categoryCount, OfficeChartLayout layout) {
        var ranges = new List<ValueRange>();
        var standardSeries = new List<OfficeSeries>();
        var stackedGroups = new Dictionary<OfficeChartType, List<OfficeSeries>>();
        for (int i = 0; i < lineSeries.Count; i++) {
            OfficeChartType kind = lineSeries[i].Kind;
            if (IsStackedLineChart(kind) || IsPercentStackedLineChart(kind)) {
                if (!stackedGroups.TryGetValue(kind, out List<OfficeSeries>? group)) {
                    group = new List<OfficeSeries>();
                    stackedGroups[kind] = group;
                }

                group.Add(lineSeries[i].Series);
            } else {
                standardSeries.Add(lineSeries[i].Series);
            }
        }

        if (standardSeries.Count > 0) {
            ranges.Add(GetCartesianValueRange(snapshot, layout, horizontalValueAxis: false));
        }

        foreach (KeyValuePair<OfficeChartType, List<OfficeSeries>> group in stackedGroups) {
            ranges.Add(IsPercentStackedLineChart(group.Key)
                ? GetPercentStackedSeriesRange(group.Value, categoryCount)
                : GetStackedSeriesRange(group.Value, categoryCount, IsOfficeChart(snapshot.Layout)));
        }

        if (ranges.Count == 0) {
            return GetCartesianValueRange(snapshot, layout, horizontalValueAxis: false);
        }

        return UnionRanges(ranges);
    }

    private static ValueRange GetAreaSeriesRenderRange(OfficeChartSnapshot snapshot, IReadOnlyList<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)> areaSeries, int categoryCount, OfficeChartLayout layout) {
        var ranges = new List<ValueRange>();
        var standardSeries = new List<OfficeSeries>();
        var stackedGroups = new Dictionary<OfficeChartType, List<OfficeSeries>>();
        for (int i = 0; i < areaSeries.Count; i++) {
            OfficeChartType kind = areaSeries[i].Kind;
            if (IsStackedAreaChart(kind) || IsPercentStackedAreaChart(kind)) {
                if (!stackedGroups.TryGetValue(kind, out List<OfficeSeries>? group)) {
                    group = new List<OfficeSeries>();
                    stackedGroups[kind] = group;
                }

                group.Add(areaSeries[i].Series);
            } else {
                standardSeries.Add(areaSeries[i].Series);
            }
        }

        if (standardSeries.Count > 0) {
            ranges.Add(GetCartesianValueRange(snapshot, layout, horizontalValueAxis: false));
        }

        foreach (KeyValuePair<OfficeChartType, List<OfficeSeries>> group in stackedGroups) {
            ranges.Add(IsPercentStackedAreaChart(group.Key)
                ? GetPercentStackedSeriesRange(group.Value, categoryCount)
                : GetStackedSeriesRange(group.Value, categoryCount, IsOfficeChart(snapshot.Layout)));
        }

        if (ranges.Count == 0) {
            return GetCartesianValueRange(snapshot, layout, horizontalValueAxis: false);
        }

        return UnionRanges(ranges);
    }

    private static double[] GetCumulative(Dictionary<OfficeChartType, double[]> cumulativeByKind, OfficeChartType kind, int categoryCount) {
        if (!cumulativeByKind.TryGetValue(kind, out double[]? values)) {
            values = new double[categoryCount];
            cumulativeByKind[kind] = values;
        }

        return values;
    }

    private static List<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)> GetRenderableAreaSeries(OfficeChartSnapshot snapshot) {
        var items = new List<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)>();
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        for (int i = 0; i < series.Count; i++) {
            OfficeChartType kind = GetEffectiveSeriesKind(snapshot, series[i]);
            if (!HasMixedCartesianSeriesKinds(snapshot) || IsAreaChart(kind)) {
                items.Add((series[i], i, kind));
            }
        }

        return items;
    }

    private static List<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)> GetRenderableLineSeries(OfficeChartSnapshot snapshot) {
        var items = new List<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)>();
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        for (int i = 0; i < series.Count; i++) {
            OfficeChartType kind = GetEffectiveSeriesKind(snapshot, series[i]);
            if (!HasMixedCartesianSeriesKinds(snapshot) || IsLineChart(kind)) {
                items.Add((series[i], i, kind));
            }
        }

        return items;
    }

    private static List<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)> GetRenderableScatterSeries(OfficeChartSnapshot snapshot) {
        if (HasMixedScatterSeriesOnCategoryAxes(snapshot)) {
            return new List<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)>();
        }

        var items = new List<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)>();
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        for (int i = 0; i < series.Count; i++) {
            OfficeChartType kind = GetEffectiveSeriesKind(snapshot, series[i]);
            if (!HasMixedCartesianSeriesKinds(snapshot) || IsScatterChart(kind)) {
                items.Add((series[i], i, kind));
            }
        }

        return items;
    }

    private static bool HasMixedScatterSeriesOnCategoryAxes(OfficeChartSnapshot snapshot) =>
        HasMixedCartesianSeriesKinds(snapshot) &&
        !IsScatterChart(snapshot.ChartType) &&
        snapshot.Data.Series.Any(series => IsScatterChart(GetEffectiveSeriesKind(snapshot, series)));

    private static IReadOnlyList<OfficeSeries> GetRenderableLegendSeries(OfficeChartSnapshot snapshot, OfficeChartStyle style) {
        IReadOnlyList<OfficeSeries> series = HasMixedScatterSeriesOnCategoryAxes(snapshot)
            ? snapshot.Data.Series.Where(item => !IsScatterChart(GetEffectiveSeriesKind(snapshot, item))).ToList()
            : snapshot.Data.Series;
        return WithTrendlineLegendEntries(snapshot, style,
            snapshot.Layout.PlotDetails?.OfficeAxisSteps == true ? GetOfficeLegendEntries(snapshot, style, series) : series, series);
    }

    /// <summary>
    /// Appends the legend entries Office lists for named trendlines after every other entry, each keyed by a line in
    /// the trendline colour; <paramref name="listedSeries"/> are the series whose trendlines the legend shows.
    /// </summary>
    private static IReadOnlyList<OfficeSeries> WithTrendlineLegendEntries(OfficeChartSnapshot snapshot, OfficeChartStyle style,
        IReadOnlyList<OfficeSeries> entries, IReadOnlyList<OfficeSeries> listedSeries) {
        if (!listedSeries.Any(item => item.Trendline?.LegendName != null)) return entries;
        var withTrendlines = new List<OfficeSeries>(entries);
        for (int index = 0; index < snapshot.Data.Series.Count; index++) {
            OfficeChartTrendline? trendline = snapshot.Data.Series[index].Trendline;
            if (trendline?.LegendName == null || !listedSeries.Contains(snapshot.Data.Series[index])) continue;
            withTrendlines.Add(new OfficeSeries(trendline.LegendName, Array.Empty<double>()) {
                Color = trendline.Color ?? GetSeriesColor(style, snapshot.Data.Series, index),
                ShowMarkers = false,
                ChartType = OfficeChartType.Line
            });
        }
        return withTrendlines;
    }

    private static void AddScatterSeries(OfficeDrawing drawing, OfficeChartSnapshot snapshot, double plotLeft,
        double plotTop, double plotWidth, double plotHeight, ChartPlotBounds clipBounds,
        OfficeChartStyle style, OfficeChartLayout layout,
        ValueRange? valueAxisRange = null, OfficeChartAxisGroup? axisGroup = null,
        double? maximumBubbleDiameterOverride = null, Action<OfficeChartPointPlacement>? pointRendered = null) {
        IReadOnlyList<string> categories = snapshot.Data.Categories;
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        if (categories.Count == 0 || series.Count == 0) {
            return;
        }

        IReadOnlyList<double> sharedXValues = GetScatterXValues(categories);
        List<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)> allScatterSeries =
            GetRenderableScatterSeries(snapshot);
        List<(OfficeSeries Series, int SourceIndex, OfficeChartType Kind)> scatterSeries = axisGroup.HasValue
            ? allScatterSeries.Where(item => item.Series.AxisGroup == axisGroup.Value).ToList()
            : allScatterSeries;
        if (scatterSeries.Count == 0) {
            return;
        }

        List<OfficeSeries> allRangeSeries = allScatterSeries.Select(item => item.Series).ToList();
        List<OfficeSeries> rangeSeries = scatterSeries.Select(item => item.Series).ToList();
        ValueRange pairedXRange = GetScatterPointRanges(allRangeSeries, sharedXValues).XRange;
        ValueRange pairedYRange = GetScatterPointRanges(rangeSeries, sharedXValues).YRange;
        ValueRange xRange = ApplyValueAxisScale(pairedXRange, layout, horizontal: true);
        ValueRange yRange = valueAxisRange ?? ApplyValueAxisScale(pairedYRange, layout, horizontal: false);
        bool clipPlot = HasExplicitValueBounds(layout, axisGroup) ||
            layout.HorizontalAxisMinimum.HasValue || layout.HorizontalAxisMaximum.HasValue;
        var centerBounds = new ChartPlotBounds(plotLeft, plotTop, plotWidth, plotHeight);
        OfficeDrawing lineGeometry = clipPlot ? new OfficeDrawing(drawing.Width, drawing.Height) : drawing;
        OfficeDrawing geometry = clipPlot ? new OfficeDrawing(drawing.Width, drawing.Height) : drawing;
        // Office draws the labels of bubbles over all bubbles.
        bool labelsOnTop = clipPlot || layout.PlotDetails?.OfficeAxisSteps == true && allRangeSeries.Any(item => item.BubbleSizes != null);
        OfficeDrawing labels = labelsOnTop ? new OfficeDrawing(drawing.Width, drawing.Height) : drawing;
        bool showNegativeBubbles = layout.PlotDetails?.ShowNegativeBubbles == true;
        double maximumBubbleSize = GetMaximumBubbleSize(allRangeSeries, showNegativeBubbles);
        double maximumBubbleDiameter = maximumBubbleDiameterOverride ??
            (maximumBubbleSize > 0D
            ? GetMaximumBubbleDiameter(plotWidth, plotHeight,
                snapshot.BubbleScalePercent)
            : 0D);
        for (int s = 0; s < scatterSeries.Count; s++) {
            OfficeSeries currentSeries = scatterSeries[s].Series;
            int sourceSeriesIndex = scatterSeries[s].SourceIndex;
            OfficeColor color = GetSeriesColor(style, series, sourceSeriesIndex);
            double strokeWidth = GetSeriesStrokeWidth(currentSeries, 1.25D);
            OfficeStrokeDashStyle dashStyle = GetSeriesStrokeDashStyle(currentSeries);
            IReadOnlyList<double> xValues = currentSeries.XValues ?? sharedXValues;
            int pointCount = Math.Min(xValues.Count, currentSeries.Values.Count);
            var points = new List<(OfficePoint Point, int SourceIndex)>(pointCount);
            var lineSegment = new List<OfficePoint>(pointCount);
            var lineIndexes = new List<int>(pointCount);
            bool drawsLine = layout.ConnectScatterPoints && currentSeries.ConnectLine && currentSeries.SeriesStyle?.ShowOutline != false;
            void AddSegment() {
                if (!drawsLine) return;
                bool smooth = currentSeries.LineDetails?.Smooth == true;
                IReadOnlyList<OfficePoint> line = lineSegment;
                if (smooth && lineSegment.Count > 0) {
                    List<OfficePoint> curve = CreateSmoothLine(lineSegment, null, out _);
                    curve.RemoveAt(curve.Count - 1);
                    line = curve;
                }
                bool shadowed = currentSeries.SeriesStyle?.Effects?.Shadow != null;
                int lineStart = lineGeometry.Elements.Count;
                if (currentSeries.LineDetails?.VariesByPoint == true && lineSegment.Count > 1) {
                    // Every point but the first ends a piece, which has the same number of steps in a smoothed line.
                    int steps = (line.Count - 1) / (lineSegment.Count - 1);
                    for (int end = 1; end < lineSegment.Count; end++)
                        AddLine(Enumerable.Range((end - 1) * steps, steps + 1).Select(index => line[index]).ToArray(), GetPointColor(currentSeries.PointColors, lineIndexes[end], color));
                } else AddLine(line, currentSeries.SeriesStyle?.OutlineColor ?? color);
                AddSeriesShadow(lineGeometry, lineStart, currentSeries.SeriesStyle);

                void AddLine(IReadOnlyList<OfficePoint> linePoints, OfficeColor lineColor) => AddScatterPlotLine(lineGeometry, linePoints, lineColor, strokeWidth, dashStyle,
                    clipPlot, xRange, yRange, centerBounds, smooth ? OfficeStrokeLineJoin.Round : currentSeries.SeriesStyle?.OutlineJoin ?? (shadowed ? OfficeStrokeLineJoin.Round : null),
                    currentSeries.SeriesStyle?.OutlineCap);
            }
            for (int i = 0; i < pointCount; i++) {
                if (!TryGetSeriesValue(currentSeries, i, out double yValue)) {
                    if (layout.BlankDisplay == OfficeChartBlankDisplay.Span) continue;
                    AddSegment();
                    lineSegment.Clear();
                    lineIndexes.Clear();
                    continue;
                }

                double xValue = xValues[i];
                if (!IsFiniteChartValue(xValue)) {
                    AddSegment();
                    lineSegment.Clear();
                    lineIndexes.Clear();
                    continue;
                }

                if (clipPlot && (xValue < xRange.Min || xValue > xRange.Max ||
                    yValue < yRange.Min || yValue > yRange.Max)) {
                    if (drawsLine) {
                        lineSegment.Add(new OfficePoint(xValue, yValue));
                        lineIndexes.Add(i);
                    }
                    continue;
                }

                double x = ToPlotX(xValue, xRange.Min, xRange.Max, plotLeft, plotWidth);
                double y = ToPlotY(yValue, yRange.Min, yRange.Max, plotTop, plotHeight);
                var point = new OfficePoint(x, y);
                points.Add((point, i));
                if (currentSeries.ErrorBars != null) {
                    AddPointErrorBars(lineGeometry, currentSeries, i, yValue, 0D, x, horizontal: false,
                        value => ToPlotY(value, yRange.Min, yRange.Max, plotTop, plotHeight), yRange);
                    AddPointErrorBars(lineGeometry, currentSeries, i, xValue, 0D, y, horizontal: true,
                        value => ToPlotX(value, xRange.Min, xRange.Max, plotLeft, plotWidth), xRange, xValues: true, spanValues: xValues);
                }
                if (drawsLine) {
                    lineSegment.Add(clipPlot ? new OfficePoint(xValue, yValue) : point);
                    lineIndexes.Add(i);
                }
            }

            AddSegment();
            for (int i = 0; i < points.Count; i++) {
                OfficePoint point = points[i].Point;
                if (clipPlot && !centerBounds.Contains(point)) continue;
                OfficeColor pointColor = GetPointColor(
                    currentSeries.PointColors, points[i].SourceIndex, color);
                if (currentSeries.BubbleSizes != null) {
                    AddBubbleMarker(geometry, currentSeries, points[i].SourceIndex, point,
                        maximumBubbleSize, maximumBubbleDiameter,
                        snapshot.BubbleSizeMode, pointColor, showNegativeBubbles, layout.PlotDetails?.SphericalBubbles == true);
                } else if (layout.ShowMarkers && currentSeries.ShowMarkers) {
                        AddMarker(geometry, WithPointMarker(currentSeries, points[i].SourceIndex), point, 5D, pointColor, 1.25D, GetPointStyle(currentSeries.PointStyles, points[i].SourceIndex));
                }

                int pointIndex = points[i].SourceIndex;
                pointRendered?.Invoke(new OfficeChartPointPlacement(point.X - 6, point.Y - 6, 12, 12, currentSeries.Name,
                    null, currentSeries.SourceXValue?.Invoke(xValues[pointIndex]) ?? xValues[pointIndex],
                    GetSourceSeriesValue(currentSeries, pointIndex, currentSeries.Values[pointIndex])));
                double x = pointIndex < xValues.Count ? currentSeries.SourceXValue?.Invoke(xValues[pointIndex]) ?? xValues[pointIndex] : 0D;
                OfficeChartLabelSettings? labelSettings = GetLabelSettings(layout, sourceSeriesIndex, pointIndex);
                string labelCategory = currentSeries.XValues != null && pointIndex < xValues.Count
                    ? layout.PlotDetails?.OfficeAxisSteps == true
                        ? FormatAxisValue(x, layout, percentDefault: false, (labelSettings != null ? labelSettings.NumberFormat : layout.DataLabelNumberFormat) ?? currentSeries.LineDetails?.XFormats?[pointIndex] ?? "General")
                        : x.ToString("0.####", LabelCulture)
                    : pointIndex < categories.Count ? categories[pointIndex] : string.Empty;
                if (currentSeries.BubbleSizes != null && layout.PlotDetails?.OfficeAxisSteps == true) {
                    AddBubbleDataLabel(labels, snapshot, layout, style, labelCategory, currentSeries, point,
                        GetBubbleDiameter(currentSeries, pointIndex, maximumBubbleSize, maximumBubbleDiameter, snapshot.BubbleSizeMode, showNegativeBubbles) / 2D,
                        sourceSeriesIndex, pointIndex, pointColor);
                    continue;
                }
                if (IsOfficeChart(layout)) {
                    AddOfficePointLabel(labels, snapshot, layout, style, labelCategory, currentSeries, pointColor, point, sourceSeriesIndex, pointIndex,
                        OfficeChartType.Scatter, 5D);
                    continue;
                }
                AddPointDataLabel(
                    labels,
                    layout,
                    style,
                    labelCategory,
                    currentSeries,
                    currentSeries.Values[pointIndex],
                    GetDataLabelCategoryTotal(series, pointIndex),
                    point.X,
                    point.Y,
                    sourceSeriesIndex,
                    pointIndex);
            }
        }
        if (clipPlot) {
            int first = drawing.Elements.Count;
            if (lineGeometry.Elements.Count > 0) AddClippedPlotGeometry(drawing, lineGeometry, centerBounds);
            // The shadows of the markers lie below the lines too.
            MoveShadowsBelow(drawing, first, clipBounds, geometry);
            AddClippedPlotGeometry(drawing, geometry, labels, clipBounds);
        } else if (labelsOnTop && labels.Elements.Count > 0) {
            drawing.AddDrawing(labels, 0D, 0D);
        }
    }

    // Radar value labels start this far right of the web's centre, in boxes this wide.
    private const double RadarValueLabelInset = 4D;
    private const double RadarValueLabelWidth = 42D;
    private const double RadarDisplayUnitLabelWidth = 80D;

    private static void AddRadarSeries(OfficeDrawing drawing, OfficeChartSnapshot snapshot, double width, double height, double contentTop, double topLegendHeight, double bottomLegendHeight, OfficeChartStyle style, OfficeChartLayout layout,
        IReadOnlyList<OfficeSeries> legendSeries) {
        IReadOnlyList<string> categories = snapshot.Data.Categories;
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        if (categories.Count < 3 || series.Count == 0) {
            return;
        }

        layout = WithoutPlainUnits(layout);
        double legendWidth = GetSeriesLegendWidth(legendSeries, width, layout);
        bool leftLegend = layout.LegendPosition == OfficeChartLegendPosition.Left;
        GetRadialPlotGeometry(width, height, contentTop, bottomLegendHeight, legendWidth,
            leftLegend, 52D, 42D, out double centerX, out double centerY, out double radius,
            out double visualWidth, out double contentHeight);
        // An outer plot area also holds the axis labels. Each category label sits RadarCategoryLabelOffset outside the
        // web in a box RadarCategoryLabelWidth wide and one label high. The outermost value label is centred on the top
        // of the web, with any display-unit label above it. Value labels start just right of the centre whatever the
        // radius, so they fit only when the area is at least twice as wide as they reach.
        double labelBoxHeight = GetAxisLabelBoxHeight(layout), valueBoxHeight = GetAxisLabelBoxHeight(WithValueAxisText(layout, horizontal: false));
        bool displayUnitLabel = !string.IsNullOrWhiteSpace(layout.VerticalAxisDisplayUnitLabel);
        double valueLabelReserve = !layout.ShowValueAxisLabels ? 0D : displayUnitLabel ? 3D * valueBoxHeight + 4D : valueBoxHeight;
        double valueLabelReach = !layout.ShowValueAxisLabels ? 0D
            : RadarValueLabelInset + (displayUnitLabel ? RadarDisplayUnitLabelWidth : RadarValueLabelWidth);
        OfficeRadarFrame? frame = IsOfficeChart(layout)
            ? CreateOfficeRadarFrame(layout, categories, width, height, contentTop, topLegendHeight, bottomLegendHeight, legendWidth) : null;
        if (frame != null) {
            (centerX, centerY, radius) = (frame.CenterX, frame.CenterY, frame.Radius);
        } else PlaceRadialPlotArea(layout, width, height,
            layout.ShowCategoryAxisLabels ? 2D * RadarCategoryLabelOffset + layout.RadarCategoryLabelWidth.ToPoints() : 0D,
            Math.Max(layout.ShowCategoryAxisLabels ? 2D * RadarCategoryLabelOffset + labelBoxHeight : 0D, valueLabelReserve),
            ref centerX, ref centerY, ref radius, valueLabelReach);
        ValueRange range = GetRadarValueRange(series, IsOfficeChart(layout));
        int rings = 4;
        if (layout.PlotDetails is { OfficeAxisSteps: true } && GetOfficeRadarScale(range, radius, layout) is ValueRange scale) {
            range = scale;
            rings = Math.Max(1, (int)Math.Round((scale.Max - scale.Min) / scale.AutoMajorUnit!.Value));
        }

        if (GetShowValueGridLines(style)) {
            for (int ring = 1; ring <= rings; ring++) {
                double ringRadius = radius * ring / rings;
                IReadOnlyList<OfficePoint> ringPoints = CreateRadarPoints(categories.Count, centerX, centerY, ringRadius);
                AddPolygonShape(drawing, ringPoints, null, GetValueGridLineColor(style), GetValueGridLineWidth(style));
            }
        }
        // Office writes the values of the axis over the series.
        if (!IsOfficeChart(layout)) AddValueLabels();

        if (GetShowCategoryGridLines(style)) {
            IReadOnlyList<OfficePoint> outerPoints = CreateRadarPoints(categories.Count, centerX, centerY, radius);
            for (int i = 0; i < outerPoints.Count; i++) {
                OfficePoint point = outerPoints[i];
                double minX = Math.Min(centerX, point.X);
                double minY = Math.Min(centerY, point.Y);
                AddShape(
                    drawing,
                    OfficeShape.Line(centerX - minX, centerY - minY, point.X - minX, point.Y - minY),
                    minX,
                    minY,
                    null,
                    GetCategoryGridLineColor(style),
                    GetCategoryGridLineWidth(style));
            }
        }

        int radarStart = drawing.Elements.Count;
        for (int s = 0; s < series.Count; s++) {
            OfficeColor color = GetSeriesColor(style, series, s);
            double strokeWidth = GetSeriesStrokeWidth(series[s], 1D);
            OfficeStrokeDashStyle dashStyle = GetSeriesStrokeDashStyle(series[s]);
            var points = new OfficePoint[categories.Count];
            var plotted = new bool[categories.Count];
            bool allPointsPlotted = true;
            for (int i = 0; i < categories.Count; i++) {
                if (!TryGetSeriesValue(series[s], i, out double value)) {
                    allPointsPlotted = false;
                    continue;
                }

                double pointRadius = radius * ToRadarRadiusRatio(value, range.Min, range.Max);
                points[i] = CreateRadarPoint(i, categories.Count, centerX, centerY, pointRadius);
                plotted[i] = true;
            }

            OfficePoint[] outlinePoints = points;
            bool spanned = false;
            if (!allPointsPlotted && layout.BlankDisplay == OfficeChartBlankDisplay.Span) {
                CompactPlottedPoints(points, plotted, out outlinePoints, out _);
                allPointsPlotted = outlinePoints.Length >= 3;
                spanned = !allPointsPlotted;
            }

            int outlineStart = drawing.Elements.Count;
            if (spanned) {
                // Two remaining points span the gap with one unfilled line; one point has no outline.
                if (outlinePoints.Length == 2 && series[s].ConnectLine && series[s].SeriesStyle?.ShowOutline != false)
                    AddPointLine(drawing, outlinePoints, series[s].SeriesStyle?.OutlineColor ?? color, strokeWidth, dashStyle);
            } else if (allPointsPlotted && series[s].LineDetails?.VariesByPoint == true && outlinePoints.Length == points.Length) {
                for (int i = 0; i < points.Length && series[s].ConnectLine; i++)
                    AddPointLine(drawing, new[] { points[i], points[(i + 1) % points.Length] }, GetPointColor(series[s].PointColors, (i + 1) % points.Length, color), strokeWidth, dashStyle);
            } else if (allPointsPlotted && (series[s].ConnectLine || layout.FillRadarSeries && layout.PlotDetails != null)) {
                bool patterned = layout.FillRadarSeries && series[s].SeriesStyle?.Fill != null;
                if (patterned) AddStyledPointPolygon(drawing, outlinePoints, color, series[s].SeriesStyle!.FillOnly(), null, 0D);
                AddPolygonShape(
                    drawing,
                    outlinePoints,
                    layout.FillRadarSeries && !patterned && series[s].SeriesStyle?.NoFill != true ? series[s].SeriesStyle?.FillColor ?? color : null,
                    series[s].SeriesStyle?.ShowOutline == false || !series[s].ConnectLine ? null : series[s].SeriesStyle?.OutlineColor ?? color,
                    strokeWidth,
                    // Office fills a radar chart read from a file with the series colour as it is stored.
                    layout.FillRadarSeries && layout.PlotDetails == null ? 0.18D : null,
                    dashStyle, series[s].SeriesStyle?.OutlineJoin,
                    layout.FillRadarSeries ? series[s].SeriesStyle : null);
            } else if (series[s].ConnectLine && series[s].SeriesStyle?.ShowOutline != false &&
                series[s].SeriesStyle?.OutlineJoin is OfficeStrokeLineJoin radarJoin) {
                AddJoinedSeriesOutline(drawing, points, series[s].SeriesStyle!.OutlineColor ?? color,
                    strokeWidth, dashStyle, radarJoin, plotted, closed: true);
            } else if (series[s].ConnectLine && series[s].SeriesStyle?.ShowOutline != false) {
                for (int i = 0; i < categories.Count; i++) {
                    int next = (i + 1) % categories.Count;
                    if (!plotted[i] || !plotted[next]) {
                        continue;
                    }

                    AddPointLine(drawing, new[] { points[i], points[next] }, series[s].SeriesStyle?.OutlineColor ?? color, strokeWidth, dashStyle);
                }
            }
            if (!layout.FillRadarSeries) AddSeriesShadow(drawing, outlineStart, series[s].SeriesStyle);
            else if (series[s].SeriesStyle?.Fill == null) AddShapeEffects(drawing, outlineStart, series[s].SeriesStyle);

            if (layout.ShowMarkers && series[s].ShowMarkers) {
                for (int i = 0; i < points.Length; i++) {
                    if (!plotted[i]) {
                        continue;
                    }

                    OfficePoint point = points[i];
                    OfficeColor pointColor = GetPointColor(series[s].PointColors, i, color);
                    AddMarker(drawing, WithPointMarker(series[s], i), point, 4D, pointColor, 1D, GetPointStyle(series[s].PointStyles, i));
                }
            }

            for (int i = 0; i < points.Length; i++) {
                if (!plotted[i]) {
                    continue;
                }

                if (IsOfficeChart(layout)) {
                    AddOfficeRadarLabel(drawing, snapshot, layout, style, categories[i], series[s], GetPointColor(series[s].PointColors, i, color), points[i],
                        i * Math.PI * 2D / categories.Count - Math.PI / 2D, radius, s, i);
                    continue;
                }
                AddPointDataLabel(
                    drawing,
                    layout,
                    style,
                    categories[i],
                    series[s],
                    series[s].Values[i],
                    GetDataLabelCategoryTotal(series, i),
                    points[i].X,
                    points[i].Y,
                    s,
                    i);
            }
        }

        MoveShadowsBelow(drawing, radarStart);
        if (IsOfficeChart(layout)) AddValueLabels();
        if (frame != null) AddOfficeRadarNames(drawing, frame, style, layout);
        else if (layout.ShowCategoryAxisLabels) AddRadarCategoryLabels(drawing, categories, centerX, centerY, radius, style, layout);
        if (layout.LegendLayout is OfficeChartManualLayout legendLayout) {
            AddPlacedSeriesLegend(drawing, legendSeries, legendLayout, width, height, contentTop - topLegendHeight, topLegendHeight,
                bottomLegendHeight, legendWidth, contentTop + 12D, Math.Max(20D, contentHeight - 24D), style, layout, snapshot.ChartType);
        } else if (layout.OverlayLegend) {
            AddOverlaySeriesLegend(drawing, legendSeries, leftLegend ? legendWidth : 0D, contentTop + 4D, visualWidth, Math.Max(20D, contentHeight - 8D), style, layout, snapshot.ChartType);
        } else {
            AddSeriesLegend(
                drawing,
                legendSeries,
                leftLegend ? 6D : width - legendWidth + 6D,
                contentTop + 12D,
                Math.Max(0D, legendWidth - 12D),
                Math.Max(20D, contentHeight - 24D),
                style,
                layout,
                snapshot.ChartType);
        }

        if (!layout.OverlayLegend && bottomLegendHeight > 0D && layout.LegendLayout == null) {
            AddSeriesLegendBand(drawing, legendSeries, 8D, height - bottomLegendHeight + 2D, Math.Max(1D, width - 16D), style, layout, snapshot.ChartType);
        }

        void AddValueLabels() {
            if (layout.ShowValueAxis) AddRadarUnit(drawing, layout, centerX, centerY, radius, style);
            if (!layout.ShowValueAxisLabels) return;
            OfficeChartStyle valueStyle = WithValueAxisText(style, layout, horizontal: false);
            OfficeChartLayout valueLayout = WithValueAxisText(layout, horizontal: false);
            double labelHeight = GetAxisLabelBoxHeight(valueLayout);
            for (int ring = layout.PlotDetails is { OfficeAxisSteps: true } ? 0 : 1; ring <= rings; ring++) {
                double tick = range.Min + (range.Max - range.Min) * ring / rings;
                double y = centerY - radius * ring / rings - labelHeight / 2D;
                AddChartText(drawing, FormatAxisLabel(tick, layout, false, layout.VerticalAxisNumberFormat, layout.VerticalAxisDisplayUnitDivisor),
                    frame != null ? centerX - OfficeRadarValueDistance - RadarValueLabelWidth : centerX + RadarValueLabelInset, y, RadarValueLabelWidth, labelHeight, valueLayout.AxisLabelFontSize.ToPoints(),
                    valueStyle.MutedTextColor, frame != null ? OfficeAlignment.Right : OfficeAlignment.Left, valueStyle,
                    valueLayout.AxisTextFontFamily, valueLayout.AxisTextFontStyle);
            }
            // The display-unit label ("Thousands") sits above the outermost ring label.
            AddAxisDisplayUnitLabel(drawing, layout.VerticalAxisDisplayUnitLabel, centerX + RadarValueLabelInset,
                centerY - radius - labelHeight * 1.5D - 2D, RadarDisplayUnitLabelWidth, valueStyle, valueLayout, OfficeAlignment.Left);
        }
    }

    private static void AddShape(OfficeDrawing drawing, OfficeShape shape, double x, double y, OfficeColor? fill, OfficeColor? stroke, double strokeWidth, OfficeStrokeDashStyle dashStyle = OfficeStrokeDashStyle.Solid) {
        shape.FillColor = fill;
        shape.StrokeColor = stroke;
        shape.StrokeWidth = strokeWidth;
        shape.StrokeDashStyle = dashStyle;
        drawing.AddShapeForClippedRendering(shape, x, y);
    }

    private static void AddPolygonShape(OfficeDrawing drawing, IReadOnlyList<OfficePoint> points, OfficeColor? fill, OfficeColor? stroke, double strokeWidth, double? fillOpacity = null, OfficeStrokeDashStyle dashStyle = OfficeStrokeDashStyle.Solid, OfficeStrokeLineJoin? strokeLineJoin = null,
        OfficeChartPointStyle? fillStyle = null) {
        if (points.Count < 3) {
            return;
        }

        double minX = points[0].X;
        double minY = points[0].Y;
        double maxX = points[0].X;
        double maxY = points[0].Y;
        for (int i = 1; i < points.Count; i++) {
            OfficePoint point = points[i];
            if (point.X < minX) {
                minX = point.X;
            }

            if (point.Y < minY) {
                minY = point.Y;
            }

            if (point.X > maxX) {
                maxX = point.X;
            }

            if (point.Y > maxY) {
                maxY = point.Y;
            }
        }

        if (maxX <= minX || maxY <= minY) {
            if (stroke.HasValue && strokeWidth > 0D) {
                var outline = new List<OfficePoint>(points.Count + 1);
                outline.AddRange(points);
                outline.Add(points[0]);
                AddPointLine(drawing, outline, stroke.Value, strokeWidth, dashStyle);
            }

            return;
        }

        OfficeShape shape = OfficeShape.Polygon(points);
        shape.FillOpacity = fillOpacity;
        shape.FillGradient = fillStyle?.GetFillGradient(shape.Width, shape.Height);
        shape.StrokeLineJoin = strokeLineJoin;
        AddShape(drawing, shape, minX, minY, fill, stroke, strokeWidth, dashStyle);
    }

    private static void AddPointLine(OfficeDrawing drawing, IReadOnlyList<OfficePoint> points, OfficeColor color, double strokeWidth, OfficeStrokeDashStyle dashStyle = OfficeStrokeDashStyle.Solid,
        OfficeStrokeLineCap? cap = null) {
        for (int i = 1; i < points.Count; i++) {
            OfficePoint previous = points[i - 1];
            OfficePoint current = points[i];
            if (previous.Equals(current)) {
                continue;
            }

            double minX = Math.Min(previous.X, current.X);
            double minY = Math.Min(previous.Y, current.Y);
            OfficeShape segment = OfficeShape.Line(previous.X - minX, previous.Y - minY, current.X - minX, current.Y - minY);
            segment.StrokeLineCap = cap;
            AddShape(
                drawing,
                segment,
                minX,
                minY,
                null,
                color,
                strokeWidth,
                dashStyle);
        }
    }

    private static OfficeColor GetCategoryAxisColor(OfficeChartStyle style) =>
        style.CategoryAxisColor ?? style.AxisColor;

    private static OfficeColor GetValueAxisColor(OfficeChartStyle style) =>
        style.ValueAxisColor ?? style.AxisColor;

    private static double GetCategoryAxisLineWidth(OfficeChartStyle style) =>
        style.CategoryAxisLineWidth?.ToPoints() ?? style.AxisLineWidth?.ToPoints() ?? 0.75D;

    private static double GetValueAxisLineWidth(OfficeChartStyle style) =>
        style.ValueAxisLineWidth?.ToPoints() ?? style.AxisLineWidth?.ToPoints() ?? 0.75D;

    private static OfficeStrokeDashStyle GetCategoryAxisLineDashStyle(OfficeChartStyle style) =>
        style.CategoryAxisLineDashStyle ?? style.AxisLineDashStyle ?? OfficeStrokeDashStyle.Solid;

    private static OfficeStrokeDashStyle GetValueAxisLineDashStyle(OfficeChartStyle style) =>
        style.ValueAxisLineDashStyle ?? style.AxisLineDashStyle ?? OfficeStrokeDashStyle.Solid;

    private static bool GetShowCategoryGridLines(OfficeChartStyle style) =>
        style.ShowCategoryGridlines.GetValueOrDefault(false);

    private static bool GetShowValueGridLines(OfficeChartStyle style) =>
        style.ShowValueGridlines ?? style.ShowGridlines;

    private static bool GetShowCategoryMinorGridLines(OfficeChartStyle style) =>
        style.ShowCategoryMinorGridlines.GetValueOrDefault(false);

    private static bool GetShowValueMinorGridLines(OfficeChartStyle style) =>
        style.ShowValueMinorGridlines.GetValueOrDefault(false);

    private static OfficeColor GetCategoryGridLineColor(OfficeChartStyle style) =>
        style.CategoryGridlineColor ?? style.GridlineColor;

    private static OfficeColor GetValueGridLineColor(OfficeChartStyle style) =>
        style.ValueGridlineColor ?? style.GridlineColor;

    private static OfficeColor GetCategoryMinorGridLineColor(OfficeChartStyle style) =>
        style.CategoryMinorGridlineColor ?? GetCategoryGridLineColor(style);

    private static OfficeColor GetValueMinorGridLineColor(OfficeChartStyle style) =>
        style.ValueMinorGridlineColor ?? GetValueGridLineColor(style);

    private static double GetCategoryGridLineWidth(OfficeChartStyle style) =>
        style.CategoryGridlineWidth?.ToPoints() ?? style.GridlineWidth.ToPoints();

    private static double GetValueGridLineWidth(OfficeChartStyle style) =>
        style.ValueGridlineWidth?.ToPoints() ?? style.GridlineWidth.ToPoints();

    private static double GetCategoryMinorGridLineWidth(OfficeChartStyle style) =>
        style.CategoryMinorGridlineWidth?.ToPoints() ?? GetCategoryGridLineWidth(style);

    private static double GetValueMinorGridLineWidth(OfficeChartStyle style) =>
        style.ValueMinorGridlineWidth?.ToPoints() ?? GetValueGridLineWidth(style);

    private static OfficeStrokeDashStyle GetCategoryGridLineDashStyle(OfficeChartStyle style) =>
        style.CategoryGridlineDashStyle ?? style.GridlineDashStyle ?? OfficeStrokeDashStyle.Solid;

    private static OfficeStrokeDashStyle GetValueGridLineDashStyle(OfficeChartStyle style) =>
        style.ValueGridlineDashStyle ?? style.GridlineDashStyle ?? OfficeStrokeDashStyle.Solid;

    private static OfficeStrokeDashStyle GetCategoryMinorGridLineDashStyle(OfficeChartStyle style) =>
        style.CategoryMinorGridlineDashStyle ?? GetCategoryGridLineDashStyle(style);

    private static OfficeStrokeDashStyle GetValueMinorGridLineDashStyle(OfficeChartStyle style) =>
        style.ValueMinorGridlineDashStyle ?? GetValueGridLineDashStyle(style);

}
