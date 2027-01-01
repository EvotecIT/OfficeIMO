namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private static void AddSecondaryAxisTitle(OfficeDrawing drawing, string title,
        double plotLeft, double plotTop, double plotWidth, double plotHeight, double verticalBandLeft, bool barChart, double unitRow, double contentTop,
        OfficeChartStyle style, OfficeChartLayout layout) {
        double fontSize = GetAxisTitleFontSize(layout);
        OfficeColor color = style.AxisTitleColor ?? style.MutedTextColor;
        string? fontFamily = layout.AxisTitleFontFamily ?? layout.AxisTextFontFamily;
        OfficeFontStyle? fontStyle = layout.AxisTitleFontStyle ?? layout.AxisTextFontStyle;
        if (!barChart) {
            AddVerticalAxisTitle(drawing, title, verticalBandLeft, plotTop, plotHeight, fontSize, color, style, fontFamily, fontStyle);
            return;
        }

        double height = Math.Max(10D, fontSize + 2D), labels = 17D + GetExtraSecondaryLabelHeight(layout) + GetSecondaryUnitHeight(layout) + unitRow;
        string[] lines = GetAxisTitleLines(title);
        // The rows stay between the chart title and the axis labels.
        int rows = Math.Max(1, (int)Math.Floor((plotTop - height - labels - contentTop) / (AxisTitleLineHeight * fontSize)) + 1);
        if (lines.Length > rows) {
            lines = lines.Take(rows).ToArray();
            ReportRenderApproximation("AxisTitle", "The end of an axis title is left out because the chart is too small for it.");
        }
        double y = Math.Max(0D, plotTop - height - labels - (lines.Length - 1) * AxisTitleLineHeight * fontSize);
        for (int line = 0; line < lines.Length; line++)
            AddChartText(drawing, lines[line], plotLeft, y + line * AxisTitleLineHeight * fontSize, plotWidth,
                height, fontSize, color, IsOfficeChart(layout) ? OfficeAlignment.Center : OfficeAlignment.Right, style, fontFamily, fontStyle);
    }

    private readonly struct SecondaryAxisRenderContext {
        internal SecondaryAxisRenderContext(bool hasSeries, ValueRange range,
            IReadOnlyList<double> majorTicks, bool usesPercentDefaults, double labelBandWidth, OfficeChartLayout axisLayout,
            bool horizontal = false) {
            HasSeries = hasSeries;
            Range = range;
            MajorTicks = majorTicks;
            UsesPercentDefaults = usesPercentDefaults;
            LabelBandWidth = labelBandWidth;
            Layout = axisLayout;
            Horizontal = horizontal;
        }

        internal bool HasSeries { get; }
        internal ValueRange Range { get; }
        internal IReadOnlyList<double> MajorTicks { get; }
        internal bool Horizontal { get; }
        internal IReadOnlyList<double> MinorTicks => GetLogarithmicMinorTicks(Layout, Horizontal, Range) ?? GetValueAxisMinorTicks(Range,
            Layout.VerticalAxisMinorUnit, MajorTicks,
            Layout.VerticalAxisMinorTickMark != OfficeChartAxisTickMark.None ||
            Layout.HorizontalAxisMinorTickMark != OfficeChartAxisTickMark.None);
        internal bool UsesPercentDefaults { get; }
        internal double LabelBandWidth { get; }
        internal OfficeChartLayout Layout { get; }
    }

    // What labels above the plot need beyond the room of 10-point ones.
    private static double GetExtraSecondaryLabelHeight(OfficeChartLayout layout) =>
        layout.SecondaryValueAxis?.Look is { } look ? 1.3D * Math.Max(0D, look.FontSize - 10D) : 0D;

    // The row of a display unit beyond the labels of a horizontal secondary axis.
    private static double GetSecondaryUnitHeight(OfficeChartLayout layout) =>
        layout.SecondaryValueAxis is { DisplayUnitLabel: not null, Look: { Deleted: false, Labels: not OfficeChartAxisTickLabelPosition.None } look } ? GetUnitRowHeight(look.FontSize) : 0D;

    // The axis all series are drawn against when Office draws only one of the two, or null.
    private static OfficeChartAxisGroup? GetOnlyValueAxis(OfficeChartLayout layout) => layout.SecondaryValueAxis?.Look is not { } look ? null :
        look.Deleted ? OfficeChartAxisGroup.Primary : !layout.ShowValueAxis ? OfficeChartAxisGroup.Secondary : null;

    private static ValueRange GetAxisGroupValueRange(OfficeChartSnapshot snapshot, OfficeChartLayout layout, OfficeChartAxisGroup group, bool barChart) =>
        GetOnlyValueAxis(layout).HasValue
            ? UnionRanges(new List<ValueRange> { GetMixedCartesianValueRange(snapshot, group), MirrorRange(
                GetMixedCartesianValueRange(snapshot, group == OfficeChartAxisGroup.Primary ? OfficeChartAxisGroup.Secondary : OfficeChartAxisGroup.Primary), layout, barChart) })
            : GetMixedCartesianValueRange(snapshot, group);

    // The range of one axis group as the other one sees it. A deleted axis keeps its direction, and reversed values are plotted negated.
    private static ValueRange MirrorRange(ValueRange range, OfficeChartLayout layout, bool barChart) =>
        IsReversedValueAxis(layout, barChart) == (layout.SecondaryValueAxis?.IsReversed == true) ? range
            : range.Mirror();

    private static OfficeChartStyle GetSecondaryAxisStyle(OfficeChartStyle style, OfficeChartLayout layout) => layout.SecondaryValueAxis?.Look is not { } look ? style : style with {
        MutedTextColor = look.TextColor, ValueAxisColor = look.Line.Color, ValueAxisLineWidth = OfficeLength.Points(look.Line.Width), ValueAxisLineDashStyle = look.Line.DashStyle
    };

    private static void AddSecondaryGridlines(OfficeDrawing drawing, SecondaryAxisRenderContext axis, OfficeChartLayout layout, double plotLeft, double plotTop, double plotWidth, double plotHeight) {
        if (layout.SecondaryValueAxis?.Look is not { Deleted: false } look) return;
        Draw(look.MinorGridlines, GetLogarithmicMinorTicks(axis.Layout, axis.Horizontal, axis.Range) ??
            GetValueAxisMinorTicks(axis.Range, axis.Layout.VerticalAxisMinorUnit, axis.MajorTicks, true));
        Draw(look.MajorGridlines, axis.MajorTicks);

        void Draw(OfficeChartAxisLine? line, IReadOnlyList<double> ticks) {
            if (line == null || line.Color.A == 0) return;
            if (axis.Horizontal) AddVerticalValueGridLines(drawing, plotLeft, plotTop, plotWidth, plotHeight, axis.Range, ticks, line.Color, line.Width, line.DashStyle);
            else AddHorizontalValueGridLines(drawing, plotLeft, plotTop, plotWidth, plotHeight, axis.Range, ticks, line.Color, line.Width, line.DashStyle);
        }
    }

    private static SecondaryAxisRenderContext CreateSecondaryAxisRenderContext(
        OfficeChartSnapshot snapshot, OfficeChartLayout layout, bool barChart, bool showLabels) {
        bool hasSeries = snapshot.Data.Series.Any(series =>
            series.AxisGroup == OfficeChartAxisGroup.Secondary);
        if (!hasSeries) {
            return new SecondaryAxisRenderContext(false, GetCartesianValueRange(snapshot),
                Array.Empty<double>(), false, 0D, layout);
        }

        OfficeChartValueAxisLayout? axis = layout.SecondaryValueAxis;
        if (axis?.Look is { } look) showLabels = !look.Deleted && look.Labels != OfficeChartAxisTickLabelPosition.None;
        OfficeChartLayout axisLayout = GetSecondaryAxisLayout(layout, barChart);
        ValueRange range = GetSecondaryValueAxisRange(snapshot, layout, axisLayout, barChart);
        // A shared secondary scale may include ordinary and percent-stacked
        // layers. Only use percent labels when every contributing layer is percent.
        bool usesPercentDefaults = snapshot.Data.Series
            .Where(series => series.AxisGroup == OfficeChartAxisGroup.Secondary)
            .All(series => IsPercentKind(GetEffectiveSeriesKind(snapshot, series)));
        IReadOnlyList<double> majorTicks = GetValueAxisMajorTicks(range, axis?.MajorUnit);
        double labelBandWidth = showLabels
            ? MeasureValueAxisLabelBandWidth(range, majorTicks, axisLayout, usesPercentDefaults,
                horizontalValueAxis: barChart)
            : 0D;
        return new SecondaryAxisRenderContext(true, range, majorTicks, usesPercentDefaults, labelBandWidth, axisLayout, barChart);
    }

    private static OfficeChartLayout GetSecondaryAxisLayout(OfficeChartLayout layout, bool barChart) {
        OfficeChartValueAxisLayout? axis = layout.SecondaryValueAxis;
        OfficeChartSecondaryAxisLook? look = axis?.Look;
        return new OfficeChartLayout() {
            PlotDetails = layout.PlotDetails is { MaximumSecondaryIntervals: int intervals } details
                ? details with { MaximumHorizontalIntervals = intervals, MaximumVerticalIntervals = intervals } : layout.PlotDetails,
            AxisLabelFontSize = look != null ? OfficeLength.Points(look.FontSize) : layout.AxisLabelFontSize,
            AxisTextFontFamily = look != null ? look.FontFamily : layout.AxisTextFontFamily,
            AxisNumberFormat = axis?.NumberFormat ?? "General",
            AxisTextFontStyle = look != null ? look.FontStyle : layout.AxisTextFontStyle,
            HorizontalAxisMinimum = axis?.Minimum,
            HorizontalAxisMaximum = axis?.Maximum,
            HorizontalAxisMajorUnit = axis?.MajorUnit,
            HorizontalAxisMinorUnit = axis?.MinorUnit,
            VerticalAxisMinimum = axis?.Minimum,
            VerticalAxisMaximum = axis?.Maximum,
            VerticalAxisMajorUnit = axis?.MajorUnit,
            VerticalAxisMinorUnit = axis?.MinorUnit,
            HorizontalAxisMajorTickMark = axis?.MajorTickMark ?? layout.HorizontalAxisMajorTickMark,
            VerticalAxisMajorTickMark = axis?.MajorTickMark ?? layout.VerticalAxisMajorTickMark,
            HorizontalAxisMinorTickMark = axis?.MinorTickMark ?? layout.HorizontalAxisMinorTickMark,
            VerticalAxisMinorTickMark = axis?.MinorTickMark ?? layout.VerticalAxisMinorTickMark,
            HorizontalAxisDisplayUnitDivisor = barChart ? axis?.DisplayUnitDivisor : null,
            HorizontalAxisDisplayUnitLabel = barChart ? axis?.DisplayUnitLabel : null,
            VerticalAxisDisplayUnitDivisor = barChart ? null : axis?.DisplayUnitDivisor,
            VerticalAxisDisplayUnitLabel = barChart ? null : axis?.DisplayUnitLabel,
            HorizontalAxisLogBase = barChart ? axis?.LogBase : null,
            VerticalAxisLogBase = barChart ? null : axis?.LogBase,
            ReverseHorizontalValueAxis = barChart && axis?.IsReversed == true,
            ReverseVerticalValueAxis = !barChart && axis?.IsReversed == true
        };
    }

    private static ValueRange GetSecondaryValueAxisRange(OfficeChartSnapshot snapshot, OfficeChartLayout layout, OfficeChartLayout axisLayout, bool barChart) =>
        GetOnlyValueAxis(layout) == OfficeChartAxisGroup.Primary
            ? MirrorRange(GetPrimaryValueAxisRange(snapshot, layout, barChart, hasSecondaryAxis: true), layout, barChart)
            : ApplyValueAxisScale(GetAxisGroupValueRange(snapshot, layout, OfficeChartAxisGroup.Secondary, barChart), axisLayout, horizontal: barChart);

    private static ValueRange GetPrimaryValueAxisRange(OfficeChartSnapshot snapshot,
        OfficeChartLayout layout, bool barChart, bool hasSecondaryAxis) =>
        !hasSecondaryAxis ? GetCartesianValueRange(snapshot, layout, horizontalValueAxis: barChart)
        : GetOnlyValueAxis(layout) == OfficeChartAxisGroup.Secondary ? MirrorRange(GetSecondaryValueAxisRange(snapshot, layout, GetSecondaryAxisLayout(layout, barChart), barChart), layout, barChart)
        : ApplyValueAxisScale(GetAxisGroupValueRange(snapshot, layout, OfficeChartAxisGroup.Primary, barChart), layout, horizontal: barChart);

    private static bool IsPercentKind(OfficeChartType kind) =>
        IsPercentStackedBarOrColumnChart(kind) || IsPercentStackedLineChart(kind) ||
        IsPercentStackedAreaChart(kind);

    private static void AddSecondaryValueAxis(OfficeDrawing drawing, SecondaryAxisRenderContext axis,
        double axisX, double plotTop, double plotHeight, OfficeChartStyle style, OfficeChartLayout layout) {
        AddShape(drawing, OfficeShape.Line(0D, 0D, 0D, plotHeight), axisX, plotTop,
            null, GetValueAxisColor(style), GetValueAxisLineWidth(style), GetValueAxisLineDashStyle(style));
        AddVerticalValueAxisMajorTickMarks(drawing, axisX, plotTop, plotHeight, axis.Range,
            axis.MajorTicks, axis.Layout.VerticalAxisMajorTickMark, GetValueAxisColor(style),
            GetValueAxisLineWidth(style), positiveOutside: true);
        AddVerticalValueAxisMinorTickMarks(drawing, axisX, plotTop, plotHeight, axis.Range,
            axis.MinorTicks, axis.Layout.VerticalAxisMinorTickMark, GetValueAxisColor(style),
            GetValueAxisLineWidth(style), positiveOutside: true);
    }

    private static void AddSecondaryValueAxisLabels(OfficeDrawing drawing, SecondaryAxisRenderContext axis,
        double plotTop, double plotHeight, double labelLeft, double labelWidth, OfficeChartStyle style, bool low) {
        AddValueAxisLabels(drawing, axis.Range, plotTop, plotHeight, labelLeft, labelWidth,
            low ? OfficeAlignment.Right : OfficeAlignment.Left, style, axis.Layout, axis.UsesPercentDefaults);
    }

    private static void AddHorizontalSecondaryValueAxis(OfficeDrawing drawing,
        SecondaryAxisRenderContext axis, double plotLeft, double axisY, double plotWidth,
        OfficeChartStyle style, OfficeChartLayout layout) {
        AddShape(drawing, OfficeShape.Line(0D, 0D, plotWidth, 0D), plotLeft, axisY,
            null, GetValueAxisColor(style), GetValueAxisLineWidth(style), GetValueAxisLineDashStyle(style));
        AddHorizontalValueAxisMajorTickMarks(drawing, plotLeft, axisY, plotWidth, axis.Range,
            axis.MajorTicks, axis.Layout.HorizontalAxisMajorTickMark, GetValueAxisColor(style),
            GetValueAxisLineWidth(style), positiveOutside: false);
        AddHorizontalValueAxisMinorTickMarks(drawing, plotLeft, axisY, plotWidth, axis.Range,
            axis.MinorTicks, axis.Layout.HorizontalAxisMinorTickMark, GetValueAxisColor(style),
            GetValueAxisLineWidth(style), positiveOutside: false);
    }

    private static void AddHorizontalSecondaryValueAxisLabels(OfficeDrawing drawing,
        SecondaryAxisRenderContext axis, double plotLeft, double labelTop, double plotWidth,
        OfficeChartStyle style, bool low) {
        AddHorizontalValueAxisLabels(drawing, axis.Range, plotLeft, labelTop, plotWidth,
            Math.Max(12D, axis.LabelBandWidth), labelsAbovePlot: !low, style, axis.Layout,
            axis.UsesPercentDefaults);
    }

    private static void AddMixedCartesianSeries(OfficeDrawing drawing, OfficeChartSnapshot snapshot,
        ValueRange primaryValueAxisRange, ValueRange secondaryValueAxisRange, bool hasSecondaryAxis,
        double plotLeft, double plotTop, double plotWidth, double plotHeight,
        double numericPlotLeft, double numericPlotTop, double numericPlotWidth,
        double numericPlotHeight, OfficeChartStyle style, OfficeChartLayout layout,
        double maximumBubbleDiameter) {
        if (layout.PlotDetails?.ParetoSeries is int columns) {
            // Each line lies over its own columns and below those of the next series.
            var bounds = new ChartPlotBounds(plotLeft, plotTop, plotWidth, plotHeight);
            var labels = new OfficeDrawing(drawing.Width, drawing.Height);
            for (int index = 0; index < columns; index++) {
                int start = drawing.Elements.Count;
                AddBarSeries(drawing, snapshot, plotLeft, plotTop, plotWidth, plotHeight, style, layout, primaryValueAxisRange,
                    OfficeChartAxisGroup.Primary, onlySeries: index, labelsAbove: labels);
                MoveShadowsBelow(drawing, start, bounds);
                AddLineSeries(drawing, snapshot, plotLeft, plotTop, plotWidth, plotHeight, style, layout, secondaryValueAxisRange,
                    OfficeChartAxisGroup.Secondary, onlySeries: columns + index);
            }
            if (labels.Elements.Count > 0) drawing.AddDrawing(labels, 0D, 0D);
            return;
        }
        AddAxisGroupSeries(drawing, snapshot, primaryValueAxisRange, OfficeChartAxisGroup.Primary,
            plotLeft, plotTop, plotWidth, plotHeight, style, layout);
        if (hasSecondaryAxis) {
            AddAxisGroupSeries(drawing, snapshot, secondaryValueAxisRange, OfficeChartAxisGroup.Secondary,
                plotLeft, plotTop, plotWidth, plotHeight, style, layout);
        }
        if (!HasMixedScatterSeriesOnCategoryAxes(snapshot) && (HasMixedCartesianSeriesKinds(snapshot) || IsScatterChart(snapshot.ChartType))) {
            AddScatterSeries(drawing, snapshot, numericPlotLeft, numericPlotTop,
                numericPlotWidth, numericPlotHeight,
                new ChartPlotBounds(plotLeft, plotTop, plotWidth, plotHeight), style, layout,
                primaryValueAxisRange, OfficeChartAxisGroup.Primary,
                maximumBubbleDiameter);
            if (hasSecondaryAxis) {
                AddScatterSeries(drawing, snapshot, numericPlotLeft, numericPlotTop,
                    numericPlotWidth, numericPlotHeight,
                    new ChartPlotBounds(plotLeft, plotTop, plotWidth, plotHeight), style, layout,
                    secondaryValueAxisRange, OfficeChartAxisGroup.Secondary,
                    maximumBubbleDiameter);
            }
        }
    }

    private static void AddAxisGroupSeries(OfficeDrawing drawing, OfficeChartSnapshot snapshot,
        ValueRange range, OfficeChartAxisGroup axisGroup, double plotLeft, double plotTop,
        double plotWidth, double plotHeight, OfficeChartStyle style, OfficeChartLayout layout) {
        if (!HasMixedCartesianSeriesKinds(snapshot)) {
            if (IsAreaChart(snapshot.ChartType)) {
                AddAreaSeries(drawing, snapshot, plotLeft, plotTop, plotWidth, plotHeight, style, layout,
                    range, axisGroup);
            } else if (IsBarOrColumnChart(snapshot.ChartType)) {
                AddBarSeries(drawing, snapshot, plotLeft, plotTop, plotWidth, plotHeight, style, layout,
                    range, axisGroup);
            } else if (IsLineChart(snapshot.ChartType)) {
                AddLineSeries(drawing, snapshot, plotLeft, plotTop, plotWidth, plotHeight, style, layout,
                    range, axisGroup);
            }
            return;
        }

        // The shadows of a group fall on the groups drawn before it.
        var bounds = new ChartPlotBounds(plotLeft, plotTop, plotWidth, plotHeight);
        int start = drawing.Elements.Count;
        AddAreaSeries(drawing, snapshot, plotLeft, plotTop, plotWidth, plotHeight, style, layout,
            range, axisGroup);
        MoveShadowsBelow(drawing, start, bounds);
        start = drawing.Elements.Count;
        AddBarSeries(drawing, snapshot, plotLeft, plotTop, plotWidth, plotHeight, style, layout,
            range, axisGroup);
        MoveShadowsBelow(drawing, start, bounds);
        AddLineSeries(drawing, snapshot, plotLeft, plotTop, plotWidth, plotHeight, style, layout,
            range, axisGroup);
    }
}
