using System.Collections.ObjectModel;
using System.Diagnostics.CodeAnalysis;

using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>
/// Reusable chart layout metadata shared by OfficeIMO chart renderers and format exporters.
/// </summary>
/// <remarks>
/// Set the values with an object initializer and derive variations with a <see langword="with"/> expression.
/// Physical sizes are <see cref="OfficeLength"/> values; ratios, counts and axis values stay plain numbers.
/// Series and point indexes are zero-based positions in plot order.
/// </remarks>
public sealed partial record OfficeChartLayout {
    internal const int MaxNumberFormatLength = 1024;
    /// <summary>Maximum length of a separator copied into each rendered data label.</summary>
    public static int MaxDataLabelSeparatorCharacters => 64;

    private double _seriesLegendWidthRatio = 0.34D;
    private double _categoryLegendWidthRatio = 0.38D;
    private OfficeLength _legendRowHeight = OfficeLength.Points(12D);
    private OfficeLength _legendSwatchSize = OfficeLength.Points(6D);
    private OfficeLength _legendTextGap = OfficeLength.Points(4D);
    private OfficeLength _legendFontSize = OfficeTheme.Default.ChartStyle.AxisFontSize;
    private string? _legendFontFamily;
    private OfficeLength _axisLabelFontSize = OfficeTheme.Default.ChartStyle.AxisFontSize;
    private string? _axisTextFontFamily;
    private OfficeLength? _axisTitleFontSize;
    private string? _axisTitleFontFamily;
    private OfficeLength _categoryAxisLabelWidth = OfficeLength.Points(54D);
    private OfficeLength _radarCategoryLabelWidth = OfficeLength.Points(42D);
    private int _maxCategoryAxisLabels = 6;
    private int _maxHorizontalCategoryAxisLabels = 7;
    private int _maxRadarCategoryLabels = 8;
    private string _dataLabelSeparator = "; ";
    private OfficeLength _dataLabelFontSize = OfficeTheme.Default.ChartStyle.AxisFontSize;
    private string? _dataLabelFontFamily;
    private string? _dataLabelNumberFormat;
    private IReadOnlyCollection<int>? _dataLabelSeriesIndexes;
    private IReadOnlyDictionary<int, IReadOnlyCollection<int>>? _dataLabelPointIndexes;
    private IReadOnlyDictionary<int, IReadOnlyCollection<int>>? _hiddenDataLabelPointIndexes;
    private IReadOnlyCollection<int>? _hiddenCategoryLegendIndexes;
    private HashSet<int>? _dataLabelSeriesIndexSet;
    private Dictionary<int, HashSet<int>>? _dataLabelPointIndexSets;
    private Dictionary<int, HashSet<int>>? _hiddenDataLabelPointIndexSets;
    private string? _axisNumberFormat;
    private string? _horizontalAxisNumberFormat;
    private string? _verticalAxisNumberFormat;
    private string? _categoryAxisNumberFormat;
    private double? _horizontalAxisDisplayUnitDivisor;
    private string? _horizontalAxisDisplayUnitLabel;
    private double? _verticalAxisDisplayUnitDivisor;
    private string? _verticalAxisDisplayUnitLabel;
    private double? _horizontalAxisMinimum;
    private double? _horizontalAxisMaximum;
    private double? _horizontalAxisMajorUnit;
    private double? _horizontalAxisMinorUnit;
    private double? _verticalAxisMinimum;
    private double? _verticalAxisMaximum;
    private double? _verticalAxisMajorUnit;
    private double? _verticalAxisMinorUnit;
    private string? _categoryAxisTitle;
    private string? _valueAxisTitle;
    private bool _showCategoryAxisLine = true;
    private bool _showValueAxisLine = true;
    private bool _showCategoryAxisLabels = true;
    private bool _showValueAxisLabels = true;
    private OfficeLength _titleTopPadding = OfficeLength.Points(5D);

    /// <summary>Creates chart layout metadata with the default OfficeIMO chart layout values.</summary>
    public OfficeChartLayout() {
    }

    /// <summary>Default premium OfficeIMO chart layout.</summary>
    public static OfficeChartLayout Default { get; } = new();

    /// <summary>Maximum chart-width ratio reserved for series legends, greater than zero and at most 0.75.</summary>
    public double SeriesLegendWidthRatio {
        get => _seriesLegendWidthRatio;
        init => _seriesLegendWidthRatio = ValidateRatio(value, nameof(SeriesLegendWidthRatio));
    }

    /// <summary>Maximum chart-width ratio reserved for category legends such as pie slices, greater than zero and at most 0.75.</summary>
    public double CategoryLegendWidthRatio {
        get => _categoryLegendWidthRatio;
        init => _categoryLegendWidthRatio = ValidateRatio(value, nameof(CategoryLegendWidthRatio));
    }

    /// <summary>Legend row height. Must be greater than zero.</summary>
    public OfficeLength LegendRowHeight {
        get => _legendRowHeight;
        init => _legendRowHeight = ValidatePositive(value, nameof(LegendRowHeight));
    }

    /// <summary>Legend color swatch size. Must be greater than zero.</summary>
    public OfficeLength LegendSwatchSize {
        get => _legendSwatchSize;
        init => _legendSwatchSize = ValidatePositive(value, nameof(LegendSwatchSize));
    }

    /// <summary>Gap between a legend swatch and its label. Must be greater than zero.</summary>
    public OfficeLength LegendTextGap {
        get => _legendTextGap;
        init => _legendTextGap = ValidatePositive(value, nameof(LegendTextGap));
    }

    /// <summary>Legend label font size. Must be greater than zero.</summary>
    public OfficeLength LegendFontSize {
        get => _legendFontSize;
        init => _legendFontSize = ValidatePositive(value, nameof(LegendFontSize));
    }

    /// <summary>Optional legend label font family. Blank values clear it.</summary>
    public string? LegendFontFamily {
        get => _legendFontFamily;
        init => _legendFontFamily = NullIfBlank(value);
    }

    /// <summary>Optional legend label font style.</summary>
    public OfficeFontStyle? LegendFontStyle { get; init; }

    /// <summary>Axis label font size. Must be greater than zero.</summary>
    public OfficeLength AxisLabelFontSize {
        get => _axisLabelFontSize;
        init => _axisLabelFontSize = ValidatePositive(value, nameof(AxisLabelFontSize));
    }

    /// <summary>Optional axis label font family and axis title fallback family. Blank values clear it.</summary>
    public string? AxisTextFontFamily {
        get => _axisTextFontFamily;
        init => _axisTextFontFamily = NullIfBlank(value);
    }

    /// <summary>Optional axis label font style and axis title fallback style.</summary>
    public OfficeFontStyle? AxisTextFontStyle { get; init; }

    /// <summary>Optional axis title font size, greater than zero when set.</summary>
    public OfficeLength? AxisTitleFontSize {
        get => _axisTitleFontSize;
        init => _axisTitleFontSize = value.HasValue ? ValidatePositive(value.Value, nameof(AxisTitleFontSize)) : null;
    }

    /// <summary>Optional axis title font family. Blank values clear it.</summary>
    public string? AxisTitleFontFamily {
        get => _axisTitleFontFamily;
        init => _axisTitleFontFamily = NullIfBlank(value);
    }

    /// <summary>Optional axis title font style.</summary>
    public OfficeFontStyle? AxisTitleFontStyle { get; init; }

    /// <summary>Maximum category-axis label width. Must be greater than zero.</summary>
    public OfficeLength CategoryAxisLabelWidth {
        get => _categoryAxisLabelWidth;
        init => _categoryAxisLabelWidth = ValidatePositive(value, nameof(CategoryAxisLabelWidth));
    }

    /// <summary>Maximum radar category label width. Must be greater than zero.</summary>
    public OfficeLength RadarCategoryLabelWidth {
        get => _radarCategoryLabelWidth;
        init => _radarCategoryLabelWidth = ValidatePositive(value, nameof(RadarCategoryLabelWidth));
    }

    /// <summary>Maximum number of category-axis labels to render on cartesian charts. Must be positive.</summary>
    public int MaxCategoryAxisLabels {
        get => _maxCategoryAxisLabels;
        init => _maxCategoryAxisLabels = ValidatePositive(value, nameof(MaxCategoryAxisLabels));
    }

    /// <summary>Maximum number of category-axis labels to render on horizontal bar charts. Must be positive.</summary>
    public int MaxHorizontalCategoryAxisLabels {
        get => _maxHorizontalCategoryAxisLabels;
        init => _maxHorizontalCategoryAxisLabels = ValidatePositive(value, nameof(MaxHorizontalCategoryAxisLabels));
    }

    /// <summary>Maximum number of category labels to render on radar charts. Must be positive.</summary>
    public int MaxRadarCategoryLabels {
        get => _maxRadarCategoryLabels;
        init => _maxRadarCategoryLabels = ValidatePositive(value, nameof(MaxRadarCategoryLabels));
    }

    /// <summary>Whether axis/category label stride should increase automatically to avoid obvious label overlap.</summary>
    public bool PreventLabelOverlap { get; init; } = true;

    /// <summary>Whether series or category legends should be rendered.</summary>
    public bool ShowLegend { get; init; } = true;

    /// <summary>Preferred legend placement when legends are rendered.</summary>
    public OfficeChartLegendPosition LegendPosition { get; init; } = OfficeChartLegendPosition.Right;

    /// <summary>Whether a legend should be drawn over the plot instead of reserving layout space.</summary>
    public bool OverlayLegend { get; init; }

    /// <summary>Whether point data labels should be rendered when supported by a chart family.</summary>
    public bool ShowDataLabels { get; init; }

    /// <summary>Whether point data labels should include values.</summary>
    public bool ShowDataLabelValues { get; init; }

    /// <summary>Whether point data labels should include percentages.</summary>
    public bool ShowDataLabelPercentages { get; init; }

    /// <summary>Whether point data labels should include category names.</summary>
    public bool ShowDataLabelCategoryNames { get; init; }

    /// <summary>Whether point data labels should include series names.</summary>
    public bool ShowDataLabelSeriesNames { get; init; }

    /// <summary>
    /// Separator used between enabled data label parts, at most <see cref="MaxDataLabelSeparatorCharacters"/> characters.
    /// Null or empty values use <c>"; "</c>.
    /// </summary>
    [AllowNull]
    public string DataLabelSeparator {
        get => _dataLabelSeparator;
        init {
            if (value?.Length > MaxDataLabelSeparatorCharacters)
                throw new ArgumentOutOfRangeException(nameof(DataLabelSeparator),
                    $"Data label separators cannot exceed {MaxDataLabelSeparatorCharacters} characters.");
            _dataLabelSeparator = string.IsNullOrEmpty(value) ? "; " : value!;
        }
    }

    /// <summary>Data label font size. Must be greater than zero.</summary>
    public OfficeLength DataLabelFontSize {
        get => _dataLabelFontSize;
        init => _dataLabelFontSize = ValidatePositive(value, nameof(DataLabelFontSize));
    }

    /// <summary>Optional data label font family. Blank values clear it.</summary>
    public string? DataLabelFontFamily {
        get => _dataLabelFontFamily;
        init => _dataLabelFontFamily = NullIfBlank(value);
    }

    /// <summary>Optional data label font style.</summary>
    public OfficeFontStyle? DataLabelFontStyle { get; init; }

    /// <summary>Preferred data label position when labels are rendered.</summary>
    public OfficeChartDataLabelPosition DataLabelPosition { get; init; } = OfficeChartDataLabelPosition.BestFit;

    /// <summary>Optional numeric format for data-label values.</summary>
    public string? DataLabelNumberFormat {
        get => _dataLabelNumberFormat;
        init => _dataLabelNumberFormat = NormalizeNumberFormat(value);
    }

    /// <summary>Optional zero-based series indexes, in plot order, that should render data labels; null means every series may render labels.</summary>
    public IReadOnlyCollection<int>? DataLabelSeriesIndexes {
        get => _dataLabelSeriesIndexes;
        init {
            _dataLabelSeriesIndexes = SnapshotIndexes(value);
            _dataLabelSeriesIndexSet = _dataLabelSeriesIndexes == null ? null : new HashSet<int>(_dataLabelSeriesIndexes);
        }
    }

    /// <summary>Optional zero-based point indexes that should render data labels, keyed by zero-based series index; null means every point may render labels.</summary>
    public IReadOnlyDictionary<int, IReadOnlyCollection<int>>? DataLabelPointIndexes {
        get => _dataLabelPointIndexes;
        init {
            _dataLabelPointIndexes = SnapshotIndexesBySeries(value);
            _dataLabelPointIndexSets = SnapshotIndexSets(_dataLabelPointIndexes);
        }
    }

    /// <summary>Optional zero-based point indexes that should suppress data labels, keyed by zero-based series index.</summary>
    public IReadOnlyDictionary<int, IReadOnlyCollection<int>>? HiddenDataLabelPointIndexes {
        get => _hiddenDataLabelPointIndexes;
        init {
            _hiddenDataLabelPointIndexes = SnapshotIndexesBySeries(value);
            _hiddenDataLabelPointIndexSets = SnapshotIndexSets(_hiddenDataLabelPointIndexes);
        }
    }

    /// <summary>Optional zero-based category or slice legend indexes that should be suppressed for category legends.</summary>
    public IReadOnlyCollection<int>? HiddenCategoryLegendIndexes {
        get => _hiddenCategoryLegendIndexes;
        init => _hiddenCategoryLegendIndexes = SnapshotIndexes(value);
    }

    internal bool IncludesDataLabelSeries(int seriesIndex) =>
        _dataLabelSeriesIndexSet == null || _dataLabelSeriesIndexSet.Contains(seriesIndex);

    internal bool HasDataLabelPointSelection(int seriesIndex) =>
        _dataLabelPointIndexSets?.ContainsKey(seriesIndex) == true;

    internal bool IncludesDataLabelPoint(int seriesIndex, int pointIndex) =>
        _dataLabelPointIndexSets?.TryGetValue(seriesIndex, out HashSet<int>? points) == true && points.Contains(pointIndex);

    internal bool HidesDataLabelPoint(int seriesIndex, int pointIndex) =>
        _hiddenDataLabelPointIndexSets?.TryGetValue(seriesIndex, out HashSet<int>? points) == true && points.Contains(pointIndex);

    /// <summary>Whether point markers should be rendered for marker-capable chart families.</summary>
    public bool ShowMarkers { get; init; } = true;

    /// <summary>Optional numeric format for value-axis labels.</summary>
    public string? AxisNumberFormat {
        get => _axisNumberFormat;
        init => _axisNumberFormat = NormalizeNumberFormat(value);
    }

    /// <summary>Optional numeric format for horizontal value-axis labels. Falls back to <see cref="AxisNumberFormat"/>.</summary>
    public string? HorizontalAxisNumberFormat {
        get => _horizontalAxisNumberFormat ?? AxisNumberFormat;
        init => _horizontalAxisNumberFormat = NormalizeNumberFormat(value);
    }

    /// <summary>Optional numeric format for vertical value-axis labels. Falls back to <see cref="AxisNumberFormat"/>.</summary>
    public string? VerticalAxisNumberFormat {
        get => _verticalAxisNumberFormat ?? AxisNumberFormat;
        init => _verticalAxisNumberFormat = NormalizeNumberFormat(value);
    }

    /// <summary>Optional numeric format for numeric category-axis labels.</summary>
    public string? CategoryAxisNumberFormat {
        get => _categoryAxisNumberFormat;
        init => _categoryAxisNumberFormat = NormalizeNumberFormat(value);
    }

    /// <summary>Optional divisor applied to horizontal value-axis labels, greater than zero when set.</summary>
    public double? HorizontalAxisDisplayUnitDivisor {
        get => _horizontalAxisDisplayUnitDivisor;
        init => _horizontalAxisDisplayUnitDivisor = ValidatePositive(value, nameof(HorizontalAxisDisplayUnitDivisor));
    }

    /// <summary>Optional display-unit label shown for horizontal value axes. Blank values clear it.</summary>
    public string? HorizontalAxisDisplayUnitLabel {
        get => _horizontalAxisDisplayUnitLabel;
        init => _horizontalAxisDisplayUnitLabel = NullIfBlank(value);
    }

    /// <summary>Optional divisor applied to vertical value-axis labels, greater than zero when set.</summary>
    public double? VerticalAxisDisplayUnitDivisor {
        get => _verticalAxisDisplayUnitDivisor;
        init => _verticalAxisDisplayUnitDivisor = ValidatePositive(value, nameof(VerticalAxisDisplayUnitDivisor));
    }

    /// <summary>Optional display-unit label shown for vertical value axes. Blank values clear it.</summary>
    public string? VerticalAxisDisplayUnitLabel {
        get => _verticalAxisDisplayUnitLabel;
        init => _verticalAxisDisplayUnitLabel = NullIfBlank(value);
    }

    /// <summary>Optional minimum for horizontal value axes.</summary>
    public double? HorizontalAxisMinimum {
        get => _horizontalAxisMinimum;
        init => _horizontalAxisMinimum = ValidateFinite(value, nameof(HorizontalAxisMinimum));
    }

    /// <summary>Optional maximum for horizontal value axes.</summary>
    public double? HorizontalAxisMaximum {
        get => _horizontalAxisMaximum;
        init => _horizontalAxisMaximum = ValidateFinite(value, nameof(HorizontalAxisMaximum));
    }

    /// <summary>Optional major tick/grid unit for horizontal value axes, greater than zero when set.</summary>
    public double? HorizontalAxisMajorUnit {
        get => _horizontalAxisMajorUnit;
        init => _horizontalAxisMajorUnit = ValidatePositive(value, nameof(HorizontalAxisMajorUnit));
    }

    /// <summary>Optional minor tick/grid unit for horizontal value axes, greater than zero when set.</summary>
    public double? HorizontalAxisMinorUnit {
        get => _horizontalAxisMinorUnit;
        init => _horizontalAxisMinorUnit = ValidatePositive(value, nameof(HorizontalAxisMinorUnit));
    }

    /// <summary>Optional minimum for vertical value axes.</summary>
    public double? VerticalAxisMinimum {
        get => _verticalAxisMinimum;
        init => _verticalAxisMinimum = ValidateFinite(value, nameof(VerticalAxisMinimum));
    }

    /// <summary>Optional maximum for vertical value axes.</summary>
    public double? VerticalAxisMaximum {
        get => _verticalAxisMaximum;
        init => _verticalAxisMaximum = ValidateFinite(value, nameof(VerticalAxisMaximum));
    }

    /// <summary>Optional major tick/grid unit for vertical value axes, greater than zero when set.</summary>
    public double? VerticalAxisMajorUnit {
        get => _verticalAxisMajorUnit;
        init => _verticalAxisMajorUnit = ValidatePositive(value, nameof(VerticalAxisMajorUnit));
    }

    /// <summary>Optional minor tick/grid unit for vertical value axes, greater than zero when set.</summary>
    public double? VerticalAxisMinorUnit {
        get => _verticalAxisMinorUnit;
        init => _verticalAxisMinorUnit = ValidatePositive(value, nameof(VerticalAxisMinorUnit));
    }

    /// <summary>Major tick mark placement for the horizontal axis.</summary>
    public OfficeChartAxisTickMark HorizontalAxisMajorTickMark { get; init; } = OfficeChartAxisTickMark.None;

    /// <summary>Major tick mark placement for the vertical axis.</summary>
    public OfficeChartAxisTickMark VerticalAxisMajorTickMark { get; init; } = OfficeChartAxisTickMark.None;

    /// <summary>Minor tick mark placement for the horizontal axis.</summary>
    public OfficeChartAxisTickMark HorizontalAxisMinorTickMark { get; init; } = OfficeChartAxisTickMark.None;

    /// <summary>Minor tick mark placement for the vertical axis.</summary>
    public OfficeChartAxisTickMark VerticalAxisMinorTickMark { get; init; } = OfficeChartAxisTickMark.None;

    /// <summary>Optional category or horizontal axis title. Blank values clear it.</summary>
    public string? CategoryAxisTitle {
        get => _categoryAxisTitle;
        init => _categoryAxisTitle = NullIfBlank(value);
    }

    /// <summary>Optional value or vertical axis title. Blank values clear it.</summary>
    public string? ValueAxisTitle {
        get => _valueAxisTitle;
        init => _valueAxisTitle = NullIfBlank(value);
    }

    /// <summary>Whether scatter points should be connected by series lines.</summary>
    public bool ConnectScatterPoints { get; init; } = true;

    /// <summary>Whether radar series polygons should be filled.</summary>
    public bool FillRadarSeries { get; init; } = true;

    /// <summary>Whether the category or horizontal axis should be rendered.</summary>
    public bool ShowCategoryAxis { get; init; } = true;

    /// <summary>Whether the value or vertical axis should be rendered.</summary>
    public bool ShowValueAxis { get; init; } = true;

    /// <summary>Whether the category or horizontal axis line should be rendered. Always false when <see cref="ShowCategoryAxis"/> is false.</summary>
    public bool ShowCategoryAxisLine {
        get => ShowCategoryAxis && _showCategoryAxisLine;
        init => _showCategoryAxisLine = value;
    }

    /// <summary>Whether the value or vertical axis line should be rendered. Always false when <see cref="ShowValueAxis"/> is false.</summary>
    public bool ShowValueAxisLine {
        get => ShowValueAxis && _showValueAxisLine;
        init => _showValueAxisLine = value;
    }

    /// <summary>Whether category or horizontal tick labels should be rendered. Always false when <see cref="ShowCategoryAxis"/> is false.</summary>
    public bool ShowCategoryAxisLabels {
        get => ShowCategoryAxis && _showCategoryAxisLabels;
        init => _showCategoryAxisLabels = value;
    }

    /// <summary>Whether value or vertical tick labels should be rendered. Always false when <see cref="ShowValueAxis"/> is false.</summary>
    public bool ShowValueAxisLabels {
        get => ShowValueAxis && _showValueAxisLabels;
        init => _showValueAxisLabels = value;
    }

    /// <summary>Preferred tick-label side for the physical horizontal axis.</summary>
    public OfficeChartAxisTickLabelPosition HorizontalAxisTickLabelPosition { get; init; } = OfficeChartAxisTickLabelPosition.NextTo;

    /// <summary>Preferred tick-label side for the physical vertical axis.</summary>
    public OfficeChartAxisTickLabelPosition VerticalAxisTickLabelPosition { get; init; } = OfficeChartAxisTickLabelPosition.NextTo;

    /// <summary>Whether category-axis slots should be rendered in reverse order.</summary>
    public bool ReverseCategoryAxis { get; init; }

    /// <summary>Whether category-axis orientation was explicitly supplied by the source chart.</summary>
    public bool CategoryAxisOrientationSpecified { get; init; }

    /// <summary>Whether the chart title should overlay the plot area instead of reserving a title band.</summary>
    public bool OverlayTitle { get; init; }

    /// <summary>Top padding before the chart title inside the chart canvas. Must not be negative.</summary>
    public OfficeLength TitleTopPadding {
        get => _titleTopPadding;
        init {
            if (value < OfficeLength.Zero)
                throw new ArgumentOutOfRangeException(nameof(TitleTopPadding), "Chart layout lengths must not be negative.");
            _titleTopPadding = value;
        }
    }

    private static double ValidateRatio(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value <= 0D) {
            throw new ArgumentOutOfRangeException(paramName, "Chart layout values must be finite positive numbers.");
        }
        if (value > 0.75D) {
            throw new ArgumentOutOfRangeException(paramName, "Chart legend width ratios must be less than or equal to 0.75.");
        }

        return value;
    }

    private static OfficeLength ValidatePositive(OfficeLength value, string paramName) {
        if (value <= OfficeLength.Zero) {
            throw new ArgumentOutOfRangeException(paramName, "Chart layout lengths must be greater than zero.");
        }

        return value;
    }

    private static double ValidatePositiveFinite(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value <= 0D) {
            throw new ArgumentOutOfRangeException(paramName, "Chart layout values must be finite positive numbers.");
        }

        return value;
    }

    private static double? ValidatePositive(double? value, string paramName) =>
        value.HasValue ? ValidatePositiveFinite(value.Value, paramName) : null;

    private static double ValidateFinite(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value)) {
            throw new ArgumentOutOfRangeException(paramName, "Chart layout values must be finite numbers.");
        }

        return value;
    }

    private static double? ValidateFinite(double? value, string paramName) =>
        value.HasValue ? ValidateFinite(value.Value, paramName) : null;

    private static int ValidatePositive(int value, string paramName) {
        if (value <= 0) {
            throw new ArgumentOutOfRangeException(paramName, "Chart layout counts must be positive.");
        }

        return value;
    }

    private static string? NullIfBlank(string? value) => string.IsNullOrWhiteSpace(value) ? null : value;

    private static string? NormalizeNumberFormat(string? value) {
        if (string.IsNullOrWhiteSpace(value)) {
            return null;
        }

        string normalized = value!.Trim();
        return normalized.Length <= MaxNumberFormatLength ? normalized : null;
    }

    private static IReadOnlyCollection<int>? SnapshotIndexes(IReadOnlyCollection<int>? indexes) {
        if (indexes == null) {
            return null;
        }

        var snapshot = new int[indexes.Count];
        int index = 0;
        foreach (int value in indexes) {
            snapshot[index++] = value;
        }

        return Array.AsReadOnly(snapshot);
    }

    private static Dictionary<int, HashSet<int>>? SnapshotIndexSets(
        IReadOnlyDictionary<int, IReadOnlyCollection<int>>? indexesBySeries) {
        if (indexesBySeries == null) return null;
        var sets = new Dictionary<int, HashSet<int>>(indexesBySeries.Count);
        foreach (KeyValuePair<int, IReadOnlyCollection<int>> pair in indexesBySeries)
            sets.Add(pair.Key, new HashSet<int>(pair.Value));
        return sets;
    }

    private static IReadOnlyDictionary<int, IReadOnlyCollection<int>>? SnapshotIndexesBySeries(
        IReadOnlyDictionary<int, IReadOnlyCollection<int>>? indexesBySeries) {
        if (indexesBySeries == null) {
            return null;
        }

        var snapshot = new Dictionary<int, IReadOnlyCollection<int>>(indexesBySeries.Count);
        foreach (KeyValuePair<int, IReadOnlyCollection<int>> pair in indexesBySeries) {
            snapshot[pair.Key] = SnapshotIndexes(pair.Value)!;
        }

        return new ReadOnlyDictionary<int, IReadOnlyCollection<int>>(snapshot);
    }
}
