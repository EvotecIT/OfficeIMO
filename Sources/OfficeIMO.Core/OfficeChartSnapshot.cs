using System.Diagnostics.CodeAnalysis;

using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>
/// Dependency-free chart snapshot that can be rendered by shared OfficeIMO visual engines.
/// </summary>
/// <remarks>
/// Set the optional presentation with an object initializer and derive variations, such as another render size,
/// with a <see langword="with"/> expression.
/// </remarks>
public sealed record OfficeChartSnapshot {
    private string _name = string.Empty;
    private OfficeLength _width = OfficeLength.Points(450D);
    private OfficeLength _height = OfficeLength.Points(270D);
    private OfficeChartStyle _style = OfficeChartStyle.Default;
    private OfficeChartLayout _layout = OfficeChartLayout.Default;
    private double _bubbleScalePercent = 100D;
    private OfficeChartBubbleSizeMode _bubbleSizeMode = OfficeChartBubbleSizeMode.Area;
    private OfficeChartRadialLayout _radialLayout = OfficeChartRadialLayout.Default;

    /// <summary>
    /// Initializes a chart snapshot for rendering.
    /// </summary>
    /// <param name="type">Chart type.</param>
    /// <param name="data">Chart category and series data.</param>
    public OfficeChartSnapshot(OfficeChartType type, OfficeChartData data) {
        ArgumentNullException.ThrowIfNull(data);
        Validate(type, data);
        ChartType = type;
        Data = data;
    }

    /// <summary>Source shape or drawing name. Null is stored as an empty string.</summary>
    [AllowNull]
    public string Name {
        get => _name;
        init => _name = value ?? string.Empty;
    }

    /// <summary>Optional display title.</summary>
    public string? Title { get; init; }

    /// <summary>Chart type.</summary>
    public OfficeChartType ChartType { get; }

    /// <summary>Chart category and series data.</summary>
    public OfficeChartData Data { get; }

    /// <summary>Requested physical render width, greater than zero. The default is 450 points.</summary>
    public OfficeLength Width {
        get => _width;
        init => _width = ValidatePositiveLength(value, nameof(Width));
    }

    /// <summary>Requested physical render height, greater than zero. The default is 270 points.</summary>
    public OfficeLength Height {
        get => _height;
        init => _height = ValidatePositiveLength(value, nameof(Height));
    }

    /// <summary>Shared chart style metadata. Null uses <see cref="OfficeChartStyle.Default"/>.</summary>
    [AllowNull]
    public OfficeChartStyle Style {
        get => _style;
        init => _style = value ?? OfficeChartStyle.Default;
    }

    /// <summary>Shared chart layout metadata. Null uses <see cref="OfficeChartLayout.Default"/>.</summary>
    [AllowNull]
    public OfficeChartLayout Layout {
        get => _layout;
        init => _layout = value ?? OfficeChartLayout.Default;
    }

    /// <summary>Bubble diameter scale as a percentage from zero through 300. The default is 100.</summary>
    public double BubbleScalePercent {
        get => _bubbleScalePercent;
        init {
            if (double.IsNaN(value) || double.IsInfinity(value) || value < 0D || value > 300D) {
                throw new ArgumentOutOfRangeException(nameof(BubbleScalePercent),
                    "Bubble scale must be a finite percentage from zero through 300.");
            }
            _bubbleScalePercent = value;
        }
    }

    /// <summary>Whether bubble values represent area or width.</summary>
    public OfficeChartBubbleSizeMode BubbleSizeMode {
        get => _bubbleSizeMode;
        init {
            if (!Enum.IsDefined(typeof(OfficeChartBubbleSizeMode), value)) {
                throw new ArgumentOutOfRangeException(nameof(BubbleSizeMode));
            }
            _bubbleSizeMode = value;
        }
    }

    /// <summary>Pie rotation and doughnut hole geometry. Null uses <see cref="OfficeChartRadialLayout.Default"/>.</summary>
    [AllowNull]
    public OfficeChartRadialLayout RadialLayout {
        get => _radialLayout;
        init => _radialLayout = value ?? OfficeChartRadialLayout.Default;
    }

    /// <summary>Returns a copy with replacement data and the same presentation.</summary>
    internal OfficeChartSnapshot WithData(OfficeChartData data) => WithData(ChartType, data);

    /// <summary>Returns a copy with a replacement layout.</summary>
    internal OfficeChartSnapshot WithLayout(OfficeChartLayout layout) {
        OfficeChartSnapshot copy = WithData(Data);
        copy._layout = layout;
        return copy;
    }

    /// <summary>Returns a copy with a replacement chart type and data and the same presentation.</summary>
    internal OfficeChartSnapshot WithData(OfficeChartType type, OfficeChartData data) =>
        new OfficeChartSnapshot(type, data) {
            _name = _name,
            Title = Title,
            _width = _width,
            _height = _height,
            _style = _style,
            _layout = _layout,
            _bubbleScalePercent = _bubbleScalePercent,
            _bubbleSizeMode = _bubbleSizeMode,
            _radialLayout = _radialLayout
        };

    private static void Validate(OfficeChartType type, OfficeChartData data) {
        for (int seriesIndex = 0; seriesIndex < data.Series.Count; seriesIndex++) {
            OfficeSeries series = data.Series[seriesIndex];
            OfficeChartType effectiveType = series.ChartType ?? type;
            if (effectiveType == OfficeChartType.Bubble &&
                type != OfficeChartType.Bubble &&
                type != OfficeChartType.Scatter) {
                throw new ArgumentException(
                    "Bubble series require a bubble or scatter snapshot with numeric axes.",
                    nameof(data));
            }
            if (effectiveType == OfficeChartType.Bubble &&
                (series.XValues == null || series.BubbleSizes == null ||
                 series.XValues.Count != series.Values.Count ||
                 series.BubbleSizes.Count != series.Values.Count)) {
                throw new ArgumentException(
                    "Bubble chart snapshots require matching X, Y, and size values for every bubble series.",
                    nameof(data));
            }
        }
    }

    private static OfficeLength ValidatePositiveLength(OfficeLength value, string paramName) {
        if (value <= OfficeLength.Zero) {
            throw new ArgumentOutOfRangeException(paramName, "Chart snapshot dimensions must be positive lengths.");
        }
        return value;
    }
}
