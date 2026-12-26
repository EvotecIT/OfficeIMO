namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private static void AddSecondaryAxisTitle(OfficeDrawing drawing, string title,
        double plotLeft, double plotTop, double plotWidth, double plotHeight, double verticalBandLeft, bool barChart, double contentTop,
        OfficeChartStyle style, OfficeChartLayout layout) {
        double fontSize = GetAxisTitleFontSize(layout);
        OfficeColor color = style.AxisTitleColor ?? style.MutedTextColor;
        string? fontFamily = layout.AxisTitleFontFamily ?? layout.AxisTextFontFamily;
        OfficeFontStyle? fontStyle = layout.AxisTitleFontStyle ?? layout.AxisTextFontStyle;
        if (!barChart) {
            AddVerticalAxisTitle(drawing, title, verticalBandLeft, plotTop, plotHeight, fontSize, color, style, fontFamily, fontStyle);
            return;
        }

        double height = Math.Max(10D, fontSize + 2D);
        string[] lines = GetAxisTitleLines(title);
        // The rows stay between the chart title and the axis labels.
        int rows = Math.Max(1, (int)Math.Floor((plotTop - height - 17D - contentTop) / (AxisTitleLineHeight * fontSize)) + 1);
        if (lines.Length > rows) {
            lines = lines.Take(rows).ToArray();
            ReportRenderApproximation("AxisTitle", "The end of an axis title is left out because the chart is too small for it.");
        }
        double y = Math.Max(0D, plotTop - height - 17D - (lines.Length - 1) * AxisTitleLineHeight * fontSize);
        for (int line = 0; line < lines.Length; line++)
            AddChartText(drawing, lines[line], plotLeft, y + line * AxisTitleLineHeight * fontSize, plotWidth,
                height, fontSize, color, OfficeAlignment.Right, style, fontFamily, fontStyle);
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

    private static SecondaryAxisRenderContext CreateSecondaryAxisRenderContext(
        OfficeChartSnapshot snapshot, OfficeChartLayout layout, bool barChart, bool showLabels) {
        bool hasSeries = snapshot.Data.Series.Any(series =>
            series.AxisGroup == OfficeChartAxisGroup.Secondary);
        if (!hasSeries) {
            return new SecondaryAxisRenderContext(false, GetCartesianValueRange(snapshot),
                Array.Empty<double>(), false, 0D, layout);
        }

        OfficeChartValueAxisLayout? axis = layout.SecondaryValueAxis;
        var axisLayout = new OfficeChartLayout() {
            PlotDetails = layout.PlotDetails,
            AxisLabelFontSize = layout.AxisLabelFontSize,
            AxisTextFontFamily = layout.AxisTextFontFamily,
            AxisNumberFormat = axis?.NumberFormat ?? "General",
            AxisTextFontStyle = layout.AxisTextFontStyle,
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
            HorizontalAxisLogBase = barChart ? axis?.LogBase : null,
            VerticalAxisLogBase = barChart ? null : axis?.LogBase,
            ReverseHorizontalValueAxis = barChart && axis?.IsReversed == true,
            ReverseVerticalValueAxis = !barChart && axis?.IsReversed == true
        };
        ValueRange range = ApplyValueAxisScale(
            GetMixedCartesianValueRange(snapshot, OfficeChartAxisGroup.Secondary), axisLayout,
            horizontal: barChart);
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

    private static ValueRange GetPrimaryValueAxisRange(OfficeChartSnapshot snapshot,
        OfficeChartLayout layout, bool barChart, bool hasSecondaryAxis) => hasSecondaryAxis
        ? ApplyValueAxisScale(GetMixedCartesianValueRange(snapshot, OfficeChartAxisGroup.Primary), layout,
            horizontal: barChart)
        : GetCartesianValueRange(snapshot, layout, horizontalValueAxis: barChart);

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
        double plotTop, double plotHeight, double labelLeft, double labelWidth, OfficeChartStyle style,
        OfficeChartLayout layout) {
        AddValueAxisLabels(drawing, axis.Range, plotTop, plotHeight, labelLeft, labelWidth,
            OfficeAlignment.Left, style, axis.Layout, axis.UsesPercentDefaults);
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
        SecondaryAxisRenderContext axis, double plotLeft, double plotTop, double plotWidth,
        OfficeChartStyle style, OfficeChartLayout layout) {
        AddHorizontalValueAxisLabels(drawing, axis.Range, plotLeft, plotTop - 13D, plotWidth,
            Math.Max(12D, axis.LabelBandWidth), labelsAbovePlot: true, style, axis.Layout,
            axis.UsesPercentDefaults);
    }

    private static void AddMixedCartesianSeries(OfficeDrawing drawing, OfficeChartSnapshot snapshot,
        ValueRange primaryValueAxisRange, ValueRange secondaryValueAxisRange, bool hasSecondaryAxis,
        double plotLeft, double plotTop, double plotWidth, double plotHeight,
        double numericPlotLeft, double numericPlotTop, double numericPlotWidth,
        double numericPlotHeight, OfficeChartStyle style, OfficeChartLayout layout,
        double maximumBubbleDiameter) {
        AddAxisGroupSeries(drawing, snapshot, primaryValueAxisRange, OfficeChartAxisGroup.Primary,
            plotLeft, plotTop, plotWidth, plotHeight, style, layout);
        if (hasSecondaryAxis) {
            AddAxisGroupSeries(drawing, snapshot, secondaryValueAxisRange, OfficeChartAxisGroup.Secondary,
                plotLeft, plotTop, plotWidth, plotHeight, style, layout);
        }
        if (!HasMixedScatterSeriesOnCategoryAxes(snapshot)) {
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

        AddAreaSeries(drawing, snapshot, plotLeft, plotTop, plotWidth, plotHeight, style, layout,
            range, axisGroup);
        AddBarSeries(drawing, snapshot, plotLeft, plotTop, plotWidth, plotHeight, style, layout,
            range, axisGroup);
        AddLineSeries(drawing, snapshot, plotLeft, plotTop, plotWidth, plotHeight, style, layout,
            range, axisGroup);
    }
}
