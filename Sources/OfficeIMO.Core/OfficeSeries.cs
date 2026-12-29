using System.Collections.ObjectModel;

using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>
/// Dependency-free chart series values used by shared OfficeIMO visual renderers.
/// </summary>
/// <remarks>
/// Set the optional appearance with an object initializer and derive variations with a <see langword="with"/>
/// expression. Every per-point list must have one entry per value. Point indexes are zero-based positions in
/// <see cref="Values"/>.
/// </remarks>
public sealed partial record OfficeSeries {
    private bool _markerVisibilitySpecified;
    private bool? _connectLine;
    private bool? _showMarkerOutline;
    private bool _showMarkers = true;
    private IReadOnlyList<double>? _xValues;
    private IReadOnlyList<double>? _bubbleSizes;
    private IReadOnlyList<OfficeColor?>? _pointColors;
    private IReadOnlyList<OfficeChartPointStyle?>? _pointStyles;
    private IReadOnlyList<int>? _pointExplosions;
    private IReadOnlyList<int>? _totals;
    private OfficeLength? _markerSize;
    private OfficeLength? _markerOutlineWidth;
    private OfficeLength? _strokeWidth;

    /// <summary>Largest pie or doughnut point explosion that the shared renderer supports.</summary>
    public const int MaximumPointExplosionPercent = 400;

    /// <summary>
    /// Initializes a chart series.
    /// </summary>
    /// <param name="name">Display name for the series.</param>
    /// <param name="values">Values aligned with the chart categories or X-axis values.</param>
    public OfficeSeries(string name, IEnumerable<double> values) {
        ArgumentNullException.ThrowIfNull(values);
        Name = name ?? string.Empty;
        Values = new ReadOnlyCollection<double>(new List<double>(values));
    }

    /// <summary>
    /// Creates a bubble-chart series with explicit control over whether bubble outlines are rendered.
    /// </summary>
    /// <param name="name">Display name for the series.</param>
    /// <param name="xValues">Numeric X-axis values.</param>
    /// <param name="yValues">Numeric Y-axis values.</param>
    /// <param name="bubbleSizes">Bubble sizes aligned with the X/Y values. Office hides a negative bubble unless the chart shows them, and rendered charts leave it out.</param>
    /// <param name="color">Optional source-defined series color.</param>
    /// <param name="pointColors">Optional source-defined colors aligned with individual bubbles.</param>
    /// <param name="showInLegend">Whether this series should appear in rendered legends.</param>
    /// <param name="markerOutlineColor">Optional source-defined bubble outline color. Defaults to <paramref name="color"/>.</param>
    /// <param name="markerOutlineWidth">Optional source-defined bubble outline physical width, greater than zero and at most 1584 points.</param>
    /// <param name="showMarkerOutline">Whether the bubble outline should be rendered.</param>
    public static OfficeSeries CreateBubble(string name, IEnumerable<double> xValues,
        IEnumerable<double> yValues, IEnumerable<double> bubbleSizes, OfficeColor? color = null,
        IEnumerable<OfficeColor?>? pointColors = null, bool showInLegend = true,
        OfficeColor? markerOutlineColor = null, OfficeLength? markerOutlineWidth = null,
        bool showMarkerOutline = true) {
        double[]? sizes = bubbleSizes?.ToArray();
        // Setting the sizes again checks that every value is finite.
        return CreateStoredBubble(name, xValues, yValues, sizes!, color, pointColors, showInLegend, markerOutlineColor,
            markerOutlineWidth, showMarkerOutline) with { BubbleSizes = sizes };
    }

    /// <summary>Creates a bubble series read from a file, whose missing X and Y values are NaN. Sizes past the last value
    /// are kept as <see cref="UnpairedBubbleSizes"/>.</summary>
    internal static OfficeSeries CreateStoredBubble(string name, IEnumerable<double> xValues,
        IEnumerable<double> yValues, IEnumerable<double> bubbleSizes, OfficeColor? color,
        IEnumerable<OfficeColor?>? pointColors, bool showInLegend = true,
        OfficeColor? markerOutlineColor = null, OfficeLength? markerOutlineWidth = null,
        bool showMarkerOutline = true) {
        ArgumentNullException.ThrowIfNull(xValues);
        ArgumentNullException.ThrowIfNull(yValues);
        ArgumentNullException.ThrowIfNull(bubbleSizes);

        double[] values = yValues.ToArray(), sizes = bubbleSizes.ToArray();
        return new OfficeSeries(name, values) {
            XValues = xValues.ToArray(),
            _bubbleSizes = sizes.Length > values.Length ? sizes.Take(values.Length).ToArray() : sizes,
            UnpairedBubbleSizes = sizes.Length > values.Length ? sizes.Skip(values.Length).ToArray() : null,
            Color = color,
            PointColors = pointColors?.ToArray(),
            ShowMarkers = true,
            ShowInLegend = showInLegend,
            ConnectLine = false,
            MarkerShape = OfficeChartMarkerShape.Circle,
            MarkerOutlineColor = markerOutlineColor ?? color,
            MarkerOutlineWidth = markerOutlineWidth,
            ChartType = OfficeChartType.Bubble,
            ShowMarkerOutline = showMarkerOutline
        };
    }

    /// <summary>Series display name.</summary>
    public string Name { get; internal init; }

    /// <summary>Series values aligned with chart categories.</summary>
    public IReadOnlyList<double> Values { get; }

    /// <summary>Optional per-series numeric X-axis values for scatter and bubble charts, one per value.</summary>
    public IReadOnlyList<double>? XValues {
        get => _xValues;
        init {
            IReadOnlyList<double>? xValues = Snapshot(value);
            if (xValues != null && xValues.Count != Values.Count)
                throw new ArgumentException("Series X-axis values must match the number of series values.", nameof(XValues));
            if (xValues != null && _bubbleSizes != null) RequireFinite(xValues, nameof(XValues), "Bubble X-axis values must contain only finite values.");
            _xValues = xValues;
        }
    }

    /// <summary>Optional per-point sizes for bubble charts, one per value. Bubble series need finite X, Y and size values.</summary>
    public IReadOnlyList<double>? BubbleSizes {
        get => _bubbleSizes;
        init {
            IReadOnlyList<double>? sizes = Snapshot(value);
            if (sizes != null) {
                if (sizes.Count != Values.Count)
                    throw new ArgumentException("Series bubble sizes must match the number of series values.", nameof(BubbleSizes));
                RequireFinite(sizes, nameof(BubbleSizes), "Bubble sizes must contain only finite values.");
                RequireFinite(Values, nameof(Values), "Bubble Y-axis values must contain only finite values.");
                if (_xValues != null) RequireFinite(_xValues, nameof(XValues), "Bubble X-axis values must contain only finite values.");
            }
            _bubbleSizes = sizes;
        }
    }

    /// <summary>Stored sizes without an X or Y value. They have no bubble, but Office counts them for the largest size.</summary>
    internal IReadOnlyList<double>? UnpairedBubbleSizes { get; init; }

    /// <summary>Optional source-defined series color.</summary>
    public OfficeColor? Color { get; init; }

    /// <summary>Optional source-defined colors aligned with individual series values.</summary>
    public IReadOnlyList<OfficeColor?>? PointColors {
        get => _pointColors;
        init {
            IReadOnlyList<OfficeColor?>? colors = Snapshot(value);
            if (colors != null && colors.Count != Values.Count)
                throw new ArgumentException("Series point colors must match the number of series values.", nameof(PointColors));
            _pointColors = colors;
        }
    }

    /// <summary>Optional series fill and outline overrides, independent of <see cref="Color"/>.</summary>
    public OfficeChartPointStyle? SeriesStyle { get; init; }

    /// <summary>
    /// Optional point styles aligned with the values; explicit fills override <see cref="PointColors"/>.
    /// Null entries inherit the series or theme appearance and any <see cref="PointColors"/> entry.
    /// </summary>
    public IReadOnlyList<OfficeChartPointStyle?>? PointStyles {
        get => _pointStyles;
        init {
            IReadOnlyList<OfficeChartPointStyle?>? styles = Snapshot(value);
            if (styles != null && styles.Count != Values.Count)
                throw new ArgumentException("Point styles must match the number of series values.", nameof(PointStyles));
            _pointStyles = styles;
        }
    }

    /// <summary>
    /// Optional pie or doughnut slice offsets, as percentages of the slice radius from zero through
    /// <see cref="MaximumPointExplosionPercent"/>. Null leaves native point offsets unchanged during data updates.
    /// </summary>
    public IReadOnlyList<int>? PointExplosions {
        get => _pointExplosions;
        init {
            IReadOnlyList<int>? explosions = Snapshot(value);
            if (explosions != null) {
                if (explosions.Count != Values.Count)
                    throw new ArgumentException("Point explosions must match the number of series values.", nameof(PointExplosions));
                foreach (int explosion in explosions)
                    if (explosion < 0 || explosion > MaximumPointExplosionPercent)
                        throw new ArgumentOutOfRangeException(nameof(PointExplosions),
                            "Point explosions must be between zero and 400 percent.");
            }
            _pointExplosions = explosions;
        }
    }

    /// <summary>
    /// Optional zero-based positions of the values that are totals in a waterfall chart. Their columns start at zero instead of
    /// where the column before ended. Null keeps the totals of an existing chart during data updates, as long as their values exist. Other chart types
    /// have no totals.
    /// </summary>
    public IReadOnlyList<int>? Totals {
        get => _totals;
        init {
            IReadOnlyList<int>? totals = value == null ? null : Snapshot(value.Distinct().OrderBy(point => point).ToArray());
            if (totals is { Count: > 0 } && (totals[0] < 0 || totals[totals.Count - 1] >= Values.Count))
                throw new ArgumentOutOfRangeException(nameof(Totals), "Totals must be positions of series values.");
            _totals = totals;
        }
    }

    /// <summary>Applies the theme's line-marker policy only when the author did not choose marker visibility.</summary>
    internal bool ResolveMarkerVisibility(OfficeChartType kind, OfficeTheme theme) =>
        MarkerShape != OfficeChartMarkerShape.None && (!HasExplicitMarkerStyle && IsLineMarkerKind(kind)
            ? theme.ChartStyle.Markers != OfficeChartMarkerShape.None || NeedsSparseLineMarkers()
            : ShowMarkers);

    internal OfficeChartMarkerShape? ResolveMarkerShape(OfficeChartType kind, OfficeTheme theme) =>
        !_markerVisibilitySpecified && IsLineMarkerKind(kind)
            ? theme.ChartStyle.Markers == OfficeChartMarkerShape.None ? OfficeChartMarkerShape.Circle : theme.ChartStyle.Markers
            : MarkerShape;

    internal bool HasExplicitMarkerVisibility => _markerVisibilitySpecified;

    // Missing values split a line into independent segments. An isolated valid value
    // needs a marker even in an otherwise long series, or it would have no painted ink.
    private bool NeedsSparseLineMarkers() {
        int finiteCount = 0;
        for (int index = 0; index < Values.Count; index++) {
            if (!IsFiniteMarkerValue(Values[index])) continue;
            finiteCount++;
            bool before = index > 0 && IsFiniteMarkerValue(Values[index - 1]);
            bool after = index + 1 < Values.Count && IsFiniteMarkerValue(Values[index + 1]);
            if (!before && !after) return true;
        }
        return finiteCount < 3;
    }

    private static bool IsFiniteMarkerValue(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    internal bool HasExplicitMarkerStyle => _markerVisibilitySpecified ||
        PointColors?.Any(color => color.HasValue) == true || PointStyles?.Any(style => style != null) == true;

    private static bool IsLineMarkerKind(OfficeChartType kind) =>
        kind is OfficeChartType.Line or OfficeChartType.LineStacked or OfficeChartType.LineStacked100;

    /// <summary>Returns a copy whose values replace the current ones point for point, keeping its appearance.</summary>
    internal OfficeSeries WithValues(IReadOnlyList<double> values) {
        if (values.Count != Values.Count) throw new ArgumentException("Replacement values must match the series length.", nameof(values));
        return CopyWith(values, XValues);
    }

    // Copies every authored setting onto new values; the plotting restatements are left unset.
    private OfficeSeries CopyWith(IReadOnlyList<double> values, IReadOnlyList<double>? xValues) =>
        new OfficeSeries(Name, values) {
            _xValues = xValues,
            _bubbleSizes = BubbleSizes,
            UnpairedBubbleSizes = UnpairedBubbleSizes,
            Color = Color,
            _pointColors = PointColors,
            SeriesStyle = SeriesStyle,
            _pointStyles = PointStyles,
            _pointExplosions = PointExplosions,
            _totals = Totals?.Where(point => point < values.Count).ToArray(),
            _showMarkers = _showMarkers,
            _markerVisibilitySpecified = _markerVisibilitySpecified,
            _markerSize = MarkerSize,
            MarkerShape = MarkerShape,
            MarkerOutlineColor = MarkerOutlineColor,
            _markerOutlineWidth = MarkerOutlineWidth,
            _showMarkerOutline = _showMarkerOutline,
            _strokeWidth = StrokeWidth,
            StrokeDashStyle = StrokeDashStyle,
            ChartType = ChartType,
            AxisGroup = AxisGroup,
            ShowInLegend = ShowInLegend,
            _connectLine = _connectLine,
            Trendline = Trendline,
            ErrorBars = ErrorBars,
            LineDetails = LineDetails,
            StoredPoints = StoredPoints
        };

    /// <summary>Restates a plotted value or X value as the source value for labels when the renderer drew this
    /// series on a logarithmic or reversed axis; null when the plotted values are the source values.</summary>
    internal Func<double, double>? SourceValue { get; private set; }

    /// <inheritdoc cref="SourceValue"/>
    internal Func<double, double>? SourceXValue { get; private set; }

    /// <summary>Plots a source X value on the transformed horizontal axis, the inverse of <see cref="SourceXValue"/>;
    /// null when the plotted X values are the source values.</summary>
    internal Func<double, double>? PlotXValue { get; private set; }

    /// <summary>Plots a source value on the series' transformed value axis; null when the plotted values are the
    /// source values.</summary>
    internal Func<double, double>? PlotValue { get; private set; }

    /// <summary>Restates a plotted value as a source value, the inverse of <see cref="PlotValue"/>. Unlike
    /// <see cref="SourceValue"/>, it is kept for stacked steps, whose labels use their source values directly.</summary>
    internal Func<double, double>? ValueFromPlot { get; private set; }

    /// <summary>The source value of each point when the values are plotted on a transformed axis, including points a
    /// logarithmic axis cannot draw; null when the plotted values are the source values.</summary>
    internal IReadOnlyList<double>? SourcePointValues { get; private set; }

    /// <summary>The source X value of each point when the X values are plotted on a transformed axis.</summary>
    internal IReadOnlyList<double>? SourcePointXValues { get; private set; }

    /// <summary>Returns a copy plotted on transformed axes, with the restatements its labels use and the source
    /// samples its trendline is fitted to.</summary>
    internal OfficeSeries WithPlottedValues(IReadOnlyList<double> values, IReadOnlyList<double>? xValues,
        Func<double, double>? sourceValue, Func<double, double>? sourceXValue,
        IReadOnlyList<double>? sourceValues = null, IReadOnlyList<double>? sourceXValues = null, Func<double, double>? plotXValue = null,
        Func<double, double>? plotValue = null, Func<double, double>? valueFromPlot = null) {
        OfficeSeries copy = CopyWith(values, xValues);
        copy.SourceValue = sourceValue;
        copy.SourceXValue = sourceXValue;
        copy.PlotXValue = sourceXValue != null ? plotXValue : null;
        copy.ValueFromPlot = valueFromPlot ?? sourceValue;
        copy.PlotValue = copy.ValueFromPlot != null ? plotValue : null;
        copy.SourcePointValues = sourceValues;
        copy.SourcePointXValues = sourceXValues;
        return copy;
    }

    /// <summary>Returns a copy plotted as steps between scaled running totals, labelled with its source values.</summary>
    internal OfficeSeries WithStackedSteps(IReadOnlyList<double> steps, IReadOnlyList<double> bases, IReadOnlyList<double> sourceValues, OfficeChartType kind) {
        OfficeSeries copy = WithPlottedValues(steps, XValues, null, SourceXValue, sourceValues, SourcePointXValues, PlotXValue, PlotValue, ValueFromPlot);
        copy.StackBases = bases;
        return copy with { ChartType = kind };
    }

    /// <summary>Where each step of a stack on a logarithmic axis starts; null when the renderer adds up the values itself.</summary>
    internal IReadOnlyList<double>? StackBases { get; private set; }

    /// <summary>The boxes drawn for the values of a box and whisker chart, by category; null for any other series.</summary>
    internal IReadOnlyList<OfficeChartBox?>? Boxes { get; init; }

    /// <summary>Returns a copy with values calculated from the stored ones, whose number may differ. Looks and labels of points go by position.</summary>
    internal OfficeSeries WithCalculatedValues(IReadOnlyList<double> values, bool keepFormat) => CopyWith(values, null) with {
        _pointColors = Fit(PointColors, values.Count),
        _pointStyles = Fit(PointStyles, values.Count),
        _pointExplosions = null,
        StoredPoints = null,
        LineDetails = LineDetails == null ? null : LineDetails with {
            ValueFormats = keepFormat && LineDetails.ValueFormats?.Shared is { } shared ? new OfficeChartSourceFormats(shared) : null
        }
    };

    /// <summary>Returns a copy with a value for each node of a hierarchy, in the format of the point at its place.</summary>
    internal OfficeSeries WithNodeValues(IReadOnlyList<double> values, IReadOnlyList<int> places) => WithCalculatedValues(values, keepFormat: false) with {
        _pointColors = null,
        _pointStyles = null,
        LineDetails = LineDetails == null ? null : LineDetails with { ValueFormats = LineDetails.ValueFormats?.Select(places) }
    };

    private static T[]? Fit<T>(IReadOnlyList<T>? items, int count) => items == null ? null
        : Enumerable.Range(0, count).Select(index => index < items.Count ? items[index] : default!).ToArray();

    /// <summary>Returns a copy with replacement point colours, keeping values and appearance.</summary>
    internal OfficeSeries WithPointColors(IReadOnlyList<OfficeColor?> pointColors) {
        if (pointColors.Count != Values.Count) throw new ArgumentException("Point colours must match the series length.", nameof(pointColors));
        return CopyWith(Values, XValues) with { _pointColors = pointColors };
    }

    /// <summary>Optional trendline fitted to this series.</summary>
    public OfficeChartTrendline? Trendline { get; init; }

    /// <summary>Native error bars read from a chart; drawn by the static renderer.</summary>
    internal IReadOnlyList<OfficeChartErrorBars>? ErrorBars { get; private init; }

    internal OfficeSeries WithErrorBars(IReadOnlyList<OfficeChartErrorBars>? errorBars) =>
        this with { ErrorBars = errorBars == null || errorBars.Count == 0 ? null : errorBars };

    /// <summary>How many of the values a chart file stores for this series. The later ones only fill up the category axis,
    /// so they stay without a point also where empty cells are drawn as zero.</summary>
    internal int? StoredPoints { get; init; }

    /// <summary>Native line and marker details read from a chart; drawn by the static renderer.</summary>
    internal OfficeSeriesLineDetails? LineDetails { get; private init; }

    internal OfficeSeries WithLineDetails(OfficeSeriesLineDetails? details) => this with { LineDetails = details };

    /// <summary>Whether this series renders markers when the chart layout enables them. When it is not set, line
    /// series follow the theme's marker policy; explicit visibility and point styling take precedence.</summary>
    public bool ShowMarkers {
        get => _showMarkers;
        init {
            _showMarkers = value;
            _markerVisibilitySpecified = true;
        }
    }

    /// <summary>Optional physical marker diameter, greater than zero. Null uses the renderer or native format default.</summary>
    public OfficeLength? MarkerSize {
        get => _markerSize;
        init {
            if (value.HasValue && value.Value <= OfficeLength.Zero)
                throw new ArgumentOutOfRangeException(nameof(MarkerSize), "Marker size must be greater than zero.");
            _markerSize = value;
        }
    }

    /// <summary>Optional source-defined marker shape.</summary>
    public OfficeChartMarkerShape? MarkerShape { get; init; }

    /// <summary>Optional source-defined marker outline color.</summary>
    public OfficeColor? MarkerOutlineColor { get; init; }

    /// <summary>Optional source-defined marker outline physical width, greater than zero and at most 1584 points.</summary>
    public OfficeLength? MarkerOutlineWidth {
        get => _markerOutlineWidth;
        init {
            OfficeChartStyleBounds.ValidateLineWidth(value, nameof(MarkerOutlineWidth));
            _markerOutlineWidth = value;
        }
    }

    /// <summary>Whether the marker or bubble outline should be rendered.</summary>
    public bool ShowMarkerOutline {
        get => _showMarkerOutline ?? true;
        init => _showMarkerOutline = value;
    }

    /// <summary>Whether the caller asked for the marker outline, so that an update brings back a hidden one.</summary>
    internal bool RequestsMarkerOutline => _showMarkerOutline == true;

    /// <summary>Optional source-defined series stroke physical width, greater than zero and at most 1584 points.</summary>
    public OfficeLength? StrokeWidth {
        get => _strokeWidth;
        init {
            OfficeChartStyleBounds.ValidateLineWidth(value, nameof(StrokeWidth));
            _strokeWidth = value;
        }
    }

    /// <summary>Optional source-defined series stroke dash style.</summary>
    public OfficeStrokeDashStyle? StrokeDashStyle { get; init; }

    /// <summary>Optional chart type of this series for combination charts, or null to use the chart's type.</summary>
    public OfficeChartType? ChartType { get; init; }

    /// <summary>Primary or secondary value axis used by combination charts.</summary>
    public OfficeChartAxisGroup AxisGroup { get; init; } = OfficeChartAxisGroup.Primary;

    /// <summary>Whether this series should appear in rendered legends.</summary>
    public bool ShowInLegend { get; init; } = true;

    /// <summary>Whether this series should render connecting line segments when the chart family supports them.</summary>
    public bool ConnectLine {
        get => _connectLine ?? true;
        init => _connectLine = value;
    }

    /// <summary>Whether the caller asked for the connecting line, which a stock chart leaves out by default.</summary>
    internal bool RequestsLine => _connectLine == true;

    private static IReadOnlyList<T>? Snapshot<T>(IReadOnlyList<T>? values) =>
        values == null ? null : new ReadOnlyCollection<T>(new List<T>(values));

    private static void RequireFinite(IReadOnlyList<double> values, string name, string message) {
        for (int index = 0; index < values.Count; index++) {
            double value = values[index];
            if (double.IsNaN(value) || double.IsInfinity(value)) throw new ArgumentOutOfRangeException(name, message);
        }
    }
}
