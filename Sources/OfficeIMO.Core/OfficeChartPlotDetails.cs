using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>Native line and marker details of one series that the static renderer draws.</summary>
internal sealed record OfficeSeriesLineDetails(bool Smooth, bool UnfilledMarkers, bool HideMarkerOutlines, double? AutomaticWidth = null) {
    /// <summary>The number formats of the source values, which data labels and data tables show.</summary>
    internal OfficeChartSourceFormats? ValueFormats { get; init; }

    /// <summary>The number formats of the X values of a scatter or bubble series.</summary>
    internal OfficeChartSourceFormats? XFormats { get; init; }

    /// <summary>The number formats of the bubble sizes, which data labels show.</summary>
    internal OfficeChartSourceFormats? SizeFormats { get; init; }

    /// <summary>The line chart group that holds the series, set when the plot has several.</summary>
    internal int? LineGroup { get; init; }

    /// <summary>The solid of the bars of a 3-D series.</summary>
    internal OfficeChartSolid Solid { get; init; }

    /// <summary>The stored fill and line of the ribbon of a 3-D line series.</summary>
    internal OfficeChartPointStyle? Ribbon { get; init; }

    /// <summary>The shadow and bevel of the markers.</summary>
    internal OfficeChartEffects? MarkerEffects { get; init; }

    /// <summary>The pattern, gradient or picture of the markers.</summary>
    internal OfficeChartPointStyle? MarkerFill { get; init; }

    /// <summary>Whether the series has no stored marker symbol, so points with colours of their own get symbols of their own too.</summary>
    internal bool AutomaticMarker { get; init; }

    /// <summary>Whether every piece of the line has the colour of the point where it ends, and every marker the symbol of its point.</summary>
    internal bool VariesByPoint { get; init; }

    internal OfficeSeriesLineDetails WithoutMarkerShadow() =>
        MarkerEffects?.Shadow == null ? this : this with { MarkerEffects = MarkerEffects with { Shadow = null } };
}

/// <summary>The markers that Office gives to series, or to the points of a series with varying colours, without stored ones.</summary>
internal static class OfficeChartAutomaticMarkers {
    private static readonly OfficeChartMarkerShape[] Shapes = {
        OfficeChartMarkerShape.Diamond, OfficeChartMarkerShape.Square, OfficeChartMarkerShape.Triangle,
        OfficeChartMarkerShape.X, OfficeChartMarkerShape.Star, OfficeChartMarkerShape.Dot,
        OfficeChartMarkerShape.Dash, OfficeChartMarkerShape.Circle, OfficeChartMarkerShape.Plus
    };

    internal static OfficeChartMarkerShape Get(uint index) => Shapes[(int)(index % (uint)Shapes.Length)];
}

/// <summary>The number formats of plotted cells: one that most share and those of single points. Null stands for General.</summary>
internal sealed record OfficeChartSourceFormats(string? Shared, IReadOnlyDictionary<int, string?>? Points = null) {
    internal string? this[int index] => Points != null && Points.TryGetValue(index, out string? own) ? own : Shared;

    internal static OfficeChartSourceFormats Create(IReadOnlyList<string?> formats) {
        string? shared = formats.Count == 0 ? null : formats[0];
        Dictionary<int, string?>? points = null;
        for (int index = 1; index < formats.Count; index++)
            if (!string.Equals(formats[index], shared, StringComparison.Ordinal)) (points ??= new Dictionary<int, string?>())[index] = formats[index];
        return new OfficeChartSourceFormats(shared, points);
    }

    /// <summary>The formats of the points at the given places, in their order.</summary>
    internal OfficeChartSourceFormats Select(IReadOnlyList<int> places) => Points == null ? this : Create(places.Select(place => this[place]).ToArray());

    internal IEnumerable<string> Distinct() => (Points?.Values ?? Enumerable.Empty<string?>()).Concat(new[] { Shared })
        .Where(format => format != null).Select(format => format!).Distinct(StringComparer.Ordinal);
}

/// <summary>What a field in the text of a data label stands for.</summary>
internal enum OfficeChartLabelField { None, Value, XValue, Category, Series, Percentage, BubbleSize, CellText }

/// <summary>A piece of the text typed into a data label. A field shows its part of the point; settings left out follow the label.</summary>
internal sealed record OfficeChartLabelRun(string Text, OfficeChartLabelField Field = OfficeChartLabelField.None) {
    internal double? FontSize { get; init; }
    internal string? FontFamily { get; init; }
    internal OfficeFontStyle? FontStyle { get; init; }
    internal OfficeColor? Color { get; init; }
}

/// <summary>The line from a point to its moved label.</summary>
internal sealed record OfficeChartLeaderLine(OfficeColor? Color, double? Width, OfficeStrokeDashStyle? Dash);

/// <summary>The label settings of single points, or of all other points of their series.</summary>
internal sealed record OfficeChartLabelSettings {
    internal bool Values { get; init; }
    internal bool Percentages { get; init; }
    internal bool Categories { get; init; }
    internal bool SeriesNames { get; init; }
    internal bool Sizes { get; init; }
    internal bool LegendKeys { get; init; }
    internal string? Separator { get; init; }
    internal string? NumberFormat { get; init; }
    internal OfficeChartDataLabelPosition Position { get; init; }
    internal OfficeLength FontSize { get; init; }
    internal string? FontFamily { get; init; }
    internal OfficeFontStyle? FontStyle { get; init; }
    internal OfficeColor? TextColor { get; init; }
    internal OfficeColor? FillColor { get; init; }
    internal OfficeColor? BorderColor { get; init; }
    internal OfficeLength? BorderWidth { get; init; }
    internal OfficeStrokeDashStyle? BorderDash { get; init; }

    /// <summary>The text typed into the label, which replaces its other parts. A run of a line break starts a new line.</summary>
    internal IReadOnlyList<OfficeChartLabelRun>? Text { get; init; }

    /// <summary>The cell texts of the points that show them.</summary>
    internal IReadOnlyDictionary<int, string>? CellTexts { get; init; }

    /// <summary>Whether the label starts with the text of its cell.</summary>
    internal bool ShowCellText { get; init; }

    internal bool LeaderLines { get; init; }

    internal OfficeChartLeaderLine? LeaderLine { get; init; }

    /// <summary>The stored size of the label, as parts of the chart's width and height.</summary>
    internal double? Width { get; init; }

    internal double? Height { get; init; }

    /// <summary>How far the label is moved from its automatic place, as parts of the chart's width and height.</summary>
    internal double MovedRight { get; init; }

    internal double MovedDown { get; init; }

    /// <summary>Whether the label shows a part, on its own or as a field in its text.</summary>
    internal bool Shows(OfficeChartLabelField field) => Text?.Any(run => run.Field == field) ?? field switch {
        OfficeChartLabelField.Value => Values,
        OfficeChartLabelField.Category or OfficeChartLabelField.XValue => Categories,
        OfficeChartLabelField.BubbleSize => Sizes,
        _ => false
    };

    internal OfficeChartLayout ApplyTo(OfficeChartLayout layout) => layout with {
        ShowDataLabels = true, ShowDataLabelValues = Values, ShowDataLabelCategoryNames = Categories, ShowDataLabelSeriesNames = SeriesNames,
        ShowDataLabelPercentages = Percentages, ShowDataLabelLeaderLines = LeaderLines, ShowDataLabelBubbleSizes = Sizes, ShowDataLabelLegendKeys = LegendKeys, DataLabelSeparator = Separator!,
        DataLabelNumberFormat = NumberFormat, DataLabelPosition = Position, DataLabelFontSize = FontSize, DataLabelFontFamily = FontFamily,
        DataLabelFontStyle = FontStyle
    };

    internal OfficeChartStyle ApplyTo(OfficeChartStyle style) => style with {
        DataLabelTextColor = TextColor, DataLabelFillColor = FillColor, DataLabelBorderColor = BorderColor, DataLabelBorderWidth = BorderWidth,
        DataLabelBorderDashStyle = BorderDash
    };
}

/// <summary>The step of a date axis.</summary>
internal enum OfficeChartDateUnit { Days, Months, Years }

/// <summary>A category axis that places its points by date. A unit left out is chosen from the dates.</summary>
internal sealed record OfficeChartDateAxis(OfficeChartDateUnit? BaseUnit, double? MajorUnit, OfficeChartDateUnit? MajorTimeUnit, string? NumberFormat) {
    /// <summary>The stored step of minor gridlines.</summary>
    internal double? MinorUnit { get; init; }

    internal OfficeChartDateUnit? MinorTimeUnit { get; init; }

    /// <summary>The first serial date shown, or null to start at the first point.</summary>
    internal double? Minimum { get; init; }

    /// <summary>The last serial date shown, or null to end at the last point.</summary>
    internal double? Maximum { get; init; }
}

/// <summary>One name of an outer category level and the first category it covers.</summary>
internal sealed record OfficeChartCategoryGroup(int Start, string Name);

/// <summary>The outer levels of nested categories, innermost first. Joined levels are written below each category name.</summary>
internal sealed record OfficeChartCategoryLevels(IReadOnlyList<IReadOnlyList<OfficeChartCategoryGroup>> Outer, bool Joined);

/// <summary>The table of values below the plot.</summary>
internal sealed record OfficeChartDataTable(bool ShowKeys, bool ShowHorizontalBorders, bool ShowVerticalBorders, bool ShowOutline,
    OfficeColor? BorderColor, double BorderWidth) {
    internal OfficeColor? TextColor { get; init; }
    internal string? FontFamily { get; init; }
    internal double? FontSize { get; init; }
    internal OfficeFontStyle? FontStyle { get; init; }
}

/// <summary>Which points a pie-of-pie or bar-of-pie chart moves to its second plot.</summary>
internal enum OfficeChartSecondPlotSplit { Automatic, Position, Percent, Value, Custom }

/// <summary>The second plot of a pie-of-pie or bar-of-pie chart.</summary>
internal sealed record OfficeChartSecondPlot(bool Bars, OfficeChartSecondPlotSplit Split, double SplitAt,
    IReadOnlyList<int> CustomPoints, int GapWidthPercent, int SizePercent, bool ShowConnectors, OfficeChartPointStyle? Connector,
    OfficeChartPointStyle? CombinedSlice = null) {
    /// <summary>The value positions drawn in the second plot, in source order.</summary>
    internal IReadOnlyList<int> SelectPoints(IReadOnlyList<double> values) {
        int count = values.Count;
        // Scaled by the largest slice, so the sum of very large values stays finite.
        double largest = values.Where(IsSlice).DefaultIfEmpty(1D).Max();
        double total = values.Where(IsSlice).Sum(value => value / largest);
        IEnumerable<int> points = Enumerable.Range(0, count);
        switch (Split) {
            case OfficeChartSecondPlotSplit.Percent: points = points.Where(index => IsSlice(values[index]) && values[index] / largest / total * 100D < SplitAt); break;
            case OfficeChartSecondPlotSplit.Value: points = points.Where(index => IsSlice(values[index]) && values[index] < SplitAt); break;
            case OfficeChartSecondPlotSplit.Custom: points = points.Where(new HashSet<int>(CustomPoints).Contains); break;
            default:
                int last = Split == OfficeChartSecondPlotSplit.Position ? (int)Math.Max(0D, Math.Min(count, SplitAt)) : (count + 2) / 3;
                points = points.Skip(count - last);
                break;
        }
        return points.ToArray();
    }

    private static bool IsSlice(double value) => value > 0D && !double.IsInfinity(value);
}

/// <summary>Bars between the first and last line series of each category.</summary>
internal sealed record OfficeChartUpDownBars(int GapWidthPercent, OfficeChartPointStyle Up, OfficeChartPointStyle Down);

/// <summary>The columns of a waterfall chart: which points are totals, for each series, and the look of increases, decreases and totals.</summary>
internal sealed record OfficeChartWaterfall(IReadOnlyList<IReadOnlyCollection<int>>? Totals = null, IReadOnlyList<OfficeChartPointStyle>? Styles = null, IReadOnlyList<bool>? Lines = null) {
    internal bool IsTotal(int series, int point) => Totals != null && series < Totals.Count && Totals[series].Contains(point);

    /// <summary>Whether a series has connector lines.</summary>
    internal bool HasLines(int series) => Lines == null || series >= Lines.Count || Lines[series];
}

/// <summary>How the stored values of an Office 2016 chart other than a waterfall become what is drawn.</summary>
internal sealed record OfficeChartCalculation(OfficeChartType Kind) {
    /// <summary>The bins of a histogram or Pareto chart; null when the values of equal names are added up instead.</summary>
    internal OfficeChartBinning? Binning { get; init; }

    /// <summary>The bins of each series of a file, in place of <see cref="Binning"/>; null for a series whose equal names are added up.</summary>
    internal IReadOnlyList<OfficeChartBinning?>? SeriesBinnings { get; init; }

    internal OfficeChartBinning? GetBinning(int series) => SeriesBinnings is { } own && series < own.Count ? own[series] : Binning;

    /// <summary>The look of the cumulative line of each series of a Pareto chart.</summary>
    internal IReadOnlyList<OfficeSeries>? Lines { get; init; }

    /// <summary>What each series of a box and whisker chart shows.</summary>
    internal IReadOnlyList<OfficeChartBoxSettings>? Boxes { get; init; }

    /// <summary>Whether a caller replaced the layout of the file, so that settings of single labels count boxes instead of the numbers of each box.</summary>
    internal bool LabelsCountBoxes { get; init; }

    /// <summary>The lines inside and around the boxes of each series that has no outline of its own.</summary>
    internal IReadOnlyList<OfficeChartPointStyle>? BoxLines { get; init; }

    /// <summary>Whether a box and whisker chart has no names, so all values of a series belong to one box.</summary>
    internal bool Unnamed { get; init; }

    /// <summary>The nodes of each series of a treemap or sunburst chart; null for charts made directly, whose names have one level.</summary>
    internal IReadOnlyList<OfficeChartHierarchyLook>? Hierarchies { get; init; }

    /// <summary>The names of the series, by position, whose values are grouped by other names than those of the first.</summary>
    internal IReadOnlyDictionary<int, OfficeChartSeriesNames> Names { get; init; } = new Dictionary<int, OfficeChartSeriesNames>();

    /// <summary>Leaves out the settings of hidden series, whose values are left out as well. The lines of a Pareto chart have no settings and are not counted.</summary>
    internal OfficeChartCalculation WithoutSeries(IReadOnlyList<bool> hidden) {
        return this with {
            SeriesBinnings = Keep(SeriesBinnings), Boxes = Keep(Boxes), BoxLines = Keep(BoxLines), Hierarchies = Keep(Hierarchies),
            Names = Names.Where(item => !IsHidden(item.Key)).ToDictionary(item => item.Key - Enumerable.Range(0, item.Key).Count(IsHidden), item => item.Value)
        };

        bool IsHidden(int index) => index < hidden.Count && hidden[index];
        T[]? Keep<T>(IReadOnlyList<T>? settings) => settings?.Where((_, index) => !IsHidden(index)).ToArray();
    }
}

internal sealed record OfficeChartSeriesNames(IReadOnlyList<string> Names, OfficeChartCategoryLevels? Levels);

/// <summary>What a file says about the names of a treemap or sunburst chart. A node is counted with those before it, a group before its members.</summary>
internal sealed record OfficeChartHierarchyLook(OfficeChartParentLabels ParentLabels, IReadOnlyDictionary<int, OfficeChartPointStyle> Styles) {
    /// <summary>The colours that the outermost names take in turn; none when the series has a fill of its own.</summary>
    internal IReadOnlyList<OfficeColor> Colors { get; init; } = Array.Empty<OfficeColor>();

    /// <summary>The colour of labels over a pale fill, unless the labels have a colour of their own.</summary>
    internal OfficeColor? DarkText { get; init; }
}

/// <summary>Where a treemap shows the outermost names.</summary>
internal enum OfficeChartParentLabels { None, Overlapping, Banner }

/// <summary>The bins of a histogram. Without a width or count the values decide.</summary>
internal sealed record OfficeChartBinning(double? Width = null, int? Count = null, bool LeftClosed = false, double? Underflow = null, double? Overflow = null);

internal sealed record OfficeChartBoxSettings(bool Inclusive = false, bool MeanLine = false, bool MeanMarker = true, bool Points = false, bool Outliers = true);

/// <summary>The statistics of one box. The points are the shown ones, with their places among the sorted values.</summary>
internal sealed record OfficeChartBox(double Low, double FirstQuartile, double Median, double ThirdQuartile, double High, double Mean,
    IReadOnlyList<(int Place, double Value)> Points, OfficeChartBoxSettings Settings, OfficeChartPointStyle? Lines) {
    /// <summary>The number of values, and the places of the whisker ends among them.</summary>
    internal int Count { get; init; }
    internal int LowPlace { get; init; }
    internal int HighPlace { get; init; }

    /// <summary>The number of the label of the lowest value. The labels of a box count its sorted values, its quartiles and its mean.
    /// Null for charts made directly, whose label settings select whole boxes.</summary>
    internal int? FirstLabel { get; init; }

    internal IEnumerable<double> Extents => Points.Select(point => point.Value).Concat(new[] { Low, High, FirstQuartile, ThirdQuartile, Settings.MeanMarker || Settings.MeanLine ? Mean : Median });
}

/// <summary>Chart-wide native plot details that only the readers set and only the static renderer draws.</summary>
internal sealed record OfficeChartPlotDetails {
    /// <summary>The lines and bars of the chart groups on the secondary axes; the ones below belong to the primary axes.</summary>
    internal OfficeChartPlotDetails? Secondary { get; init; }

    /// <summary>The details of the chart groups on one pair of axes.</summary>
    internal OfficeChartPlotDetails? ForAxisGroup(OfficeChartAxisGroup? group) => group == OfficeChartAxisGroup.Secondary ? Secondary : this;

    /// <summary>The details of each line chart group when the plot has several; they replace the ones of the axis group.</summary>
    internal IReadOnlyDictionary<int, OfficeChartPlotDetails>? LineGroups { get; init; }

    /// <summary>Whether the line chart group has the high-low lines of the layout; null when the plot has one group.</summary>
    internal bool? HighLowLines { get; init; }

    /// <summary>Lines from the highest line-series point of each category to the category axis.</summary>
    internal OfficeChartPointStyle? LineDropLines { get; init; }

    /// <summary>Lines from the highest area-series point of each category to the category axis.</summary>
    internal OfficeChartPointStyle? AreaDropLines { get; init; }

    /// <summary>Lines that join each stacked series from one bar to the next.</summary>
    internal OfficeChartPointStyle? SeriesLines { get; init; }

    internal OfficeChartUpDownBars? UpDownBars { get; init; }

    /// <summary>The totals and colours of a waterfall chart; its connector lines are the series lines.</summary>
    internal OfficeChartWaterfall? Waterfall { get; init; }

    /// <summary>Whether the room beyond the values is a part of the distance between them, also on an axis that starts at zero.</summary>
    internal bool HeadroomFromSpan { get; init; }

    /// <summary>The number of column series of a Pareto chart, which are followed by as many lines.</summary>
    internal int? ParetoSeries { get; init; }

    /// <summary>What has to be calculated from the values before they are drawn.</summary>
    internal OfficeChartCalculation? Calculation { get; init; }

    /// <summary>Whether bars leave out the labels that are wider than they are.</summary>
    internal bool FitsLabelsInBars { get; init; }

    /// <summary>The height that long names below the columns or boxes of an Office 2016 chart take a share of; null for the other charts.</summary>
    internal double? NameHeight { get; init; }

    internal OfficeChartSecondPlot? SecondPlot { get; init; }

    internal OfficeChartDateAxis? DateAxis { get; init; }

    /// <summary>The view of a 3-D chart; null for a flat one.</summary>
    internal OfficeChartThreeD? ThreeD { get; init; }

    /// <summary>Whether the serial dates of the chart count from 1904 instead of 1900.</summary>
    internal bool Date1904 { get; init; }

    /// <summary>The number formats of numeric categories, for labels that follow their cells.</summary>
    internal OfficeChartSourceFormats? CategoryFormats { get; init; }

    internal OfficeChartCategoryLevels? CategoryLevels { get; init; }

    internal OfficeChartDataTable? DataTable { get; init; }

    /// <summary>The place of every category on the date axis, set while the chart is rendered.</summary>
    internal OfficeChartDrawingRenderer.DateSlots? DateSlots { get; init; }

    /// <summary>Whether automatic value axes use Office's intervals.</summary>
    internal bool OfficeAxisSteps { get; init; }

    /// <summary>Whether bubbles of a negative size are drawn, in white with a black outline.</summary>
    internal bool ShowNegativeBubbles { get; init; }

    /// <summary>Whether the bubbles of a chart that varies colours by point keep the stored fill of their series.</summary>
    internal bool KeepsBubbleFill { get; init; }

    /// <summary>Whether bubbles are drawn as spheres.</summary>
    internal bool SphericalBubbles { get; init; }

    /// <summary>The diameter of the largest bubble, set while the chart is rendered.</summary>
    internal double? BubbleDiameter { get; init; }

    /// <summary>How far automatic axes reach past the bubbles, as a part of their range; set while the chart is rendered.</summary>
    internal double? BubbleAxisMargin { get; init; }

    /// <summary>The most rows a legend above or below the plot gets, set while the chart is rendered.</summary>
    internal int? MaximumLegendRows { get; init; }

    /// <summary>The most intervals an automatic horizontal value axis gets, set while the chart is rendered.</summary>
    internal int? MaximumHorizontalIntervals { get; init; }

    /// <summary>The most intervals an automatic vertical value axis gets, set while the chart is rendered.</summary>
    internal int? MaximumVerticalIntervals { get; init; }

    /// <summary>The most intervals an automatic secondary value axis is divided into, which follow the size of its own labels.</summary>
    internal int? MaximumSecondaryIntervals { get; init; }
}
