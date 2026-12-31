using System.Collections.ObjectModel;
using System.Diagnostics.CodeAnalysis;

using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>
/// Reusable chart style metadata shared by OfficeIMO chart renderers and format exporters.
/// </summary>
/// <remarks>
/// Set the values with an object initializer and derive variations with a <see langword="with"/> expression.
/// Unset colours, fonts and widths follow <see cref="OfficeTheme.Default"/>. Widths and font sizes are
/// <see cref="OfficeLength"/> values.
/// </remarks>
public sealed record OfficeChartStyle {
    private static readonly OfficeTheme Theme = OfficeTheme.Default;
    private IReadOnlyList<OfficeColor> _seriesPalette = CreateDefaultPalette();
    private string _fontFamily = Theme.ChartStyle.AxisFont.Family;
    private bool _fontFamilySpecified;
    private OfficeColor? _titleColor;
    private string? _titleFontFamily;

    private OfficeLength? _legendBorderWidth;
    private OfficeLength? _dataLabelBorderWidth;
    private OfficeLength _titleFontSize = Theme.ChartStyle.TitleFontSize;
    private OfficeLength? _chartBorderWidth;
    private OfficeLength? _plotAreaBorderWidth;
    private OfficeLength? _axisLineWidth;
    private OfficeLength? _categoryAxisLineWidth;
    private OfficeLength? _valueAxisLineWidth;
    private OfficeLength _gridlineWidth = Theme.ChartStyle.GridlineWidth;
    private OfficeLength? _categoryGridlineWidth;
    private OfficeLength? _valueGridlineWidth;
    private OfficeLength? _categoryMinorGridlineWidth;
    private OfficeLength? _valueMinorGridlineWidth;

    /// <summary>Creates chart style metadata with the default OfficeIMO chart style.</summary>
    public OfficeChartStyle() {
    }

    /// <summary>Default premium OfficeIMO chart style.</summary>
    public static OfficeChartStyle Default { get; } = new();

    /// <summary>Series and slice palette, used in order and repeated. Null uses the theme palette; it cannot be empty.</summary>
    [AllowNull]
    public IReadOnlyList<OfficeColor> SeriesPalette {
        get => _seriesPalette;
        init {
            if (value == null) {
                _seriesPalette = CreateDefaultPalette();
                return;
            }
            var colors = new List<OfficeColor>(value);
            if (colors.Count == 0) throw new ArgumentException("The series palette cannot be empty.", nameof(SeriesPalette));
            _seriesPalette = new ReadOnlyCollection<OfficeColor>(colors);
        }
    }

    /// <summary>Chart text font family. Null or blank values use the theme axis font.</summary>
    [AllowNull]
    public string FontFamily {
        get => _fontFamily;
        init {
            _fontFamilySpecified = !string.IsNullOrWhiteSpace(value);
            _fontFamily = _fontFamilySpecified ? value! : Theme.ChartStyle.AxisFont.Family;
        }
    }

    /// <summary>Chart background fill.</summary>
    public OfficeColor BackgroundColor {
        get => _backgroundColor;
        init {
            _backgroundColor = value;
            BackgroundFill = null;
        }
    }

    private readonly OfficeColor _backgroundColor = OfficeColor.White;

    /// <summary>The gradient, pattern or picture of the chart area, which a new <see cref="BackgroundColor"/> replaces.</summary>
    internal OfficeChartPointStyle? BackgroundFill { get; init; }

    /// <summary>Chart border color.</summary>
    public OfficeColor BorderColor { get; init; } = Theme.Surfaces.Rule.Resolve(Theme);

    /// <summary>Axis line color.</summary>
    public OfficeColor AxisColor { get; init; } = Theme.ChartStyle.AxisLineColor.Resolve(Theme);

    /// <summary>Optional category axis line color override.</summary>
    public OfficeColor? CategoryAxisColor { get; init; }

    /// <summary>Optional value axis line color override.</summary>
    public OfficeColor? ValueAxisColor { get; init; }

    /// <summary>Gridline color.</summary>
    public OfficeColor GridlineColor { get; init; } = Theme.ChartStyle.GridlineColor.Resolve(Theme);

    /// <summary>Optional category axis major-gridline color override.</summary>
    public OfficeColor? CategoryGridlineColor { get; init; }

    /// <summary>Optional value axis major-gridline color override.</summary>
    public OfficeColor? ValueGridlineColor { get; init; }

    /// <summary>Optional category axis minor-gridline color override.</summary>
    public OfficeColor? CategoryMinorGridlineColor { get; init; }

    /// <summary>Optional value axis minor-gridline color override.</summary>
    public OfficeColor? ValueMinorGridlineColor { get; init; }

    /// <summary>Primary chart text color.</summary>
    public OfficeColor TextColor { get; init; } = Theme.Palette.Text;

    /// <summary>Optional legend text color.</summary>
    public OfficeColor? LegendTextColor { get; init; }

    /// <summary>Optional legend frame fill.</summary>
    public OfficeColor? LegendBackgroundColor { get; init; }

    /// <summary>Optional legend frame border colour.</summary>
    public OfficeColor? LegendBorderColor { get; init; }

    /// <summary>Optional legend frame border width, greater than zero when set.</summary>
    public OfficeLength? LegendBorderWidth {
        get => _legendBorderWidth;
        init {
            OfficeChartStyleBounds.ValidateLineWidth(value, nameof(LegendBorderWidth));
            _legendBorderWidth = value;
        }
    }

    /// <summary>Optional data label text color.</summary>
    public OfficeColor? DataLabelTextColor { get; init; }

    /// <summary>Optional data label box fill color.</summary>
    public OfficeColor? DataLabelFillColor { get; init; }

    /// <summary>Optional data label box border color.</summary>
    public OfficeColor? DataLabelBorderColor { get; init; }

    /// <summary>Optional data label box border width, greater than zero when set.</summary>
    public OfficeLength? DataLabelBorderWidth {
        get => _dataLabelBorderWidth;
        init {
            OfficeChartStyleBounds.ValidateLineWidth(value, nameof(DataLabelBorderWidth));
            _dataLabelBorderWidth = value;
        }
    }

    /// <summary>Optional data label box border dash style.</summary>
    public OfficeStrokeDashStyle? DataLabelBorderDashStyle { get; init; }

    /// <summary>Secondary chart text color for axis and category labels.</summary>
    public OfficeColor MutedTextColor { get; init; } = Theme.ChartStyle.AxisTextColor.Resolve(Theme);

    /// <summary>Optional axis title text color.</summary>
    public OfficeColor? AxisTitleColor { get; init; }

    /// <summary>Chart title color. Defaults to <see cref="TextColor"/>.</summary>
    public OfficeColor TitleColor {
        get => _titleColor ?? TextColor;
        init => _titleColor = value;
    }

    /// <summary>Optional chart title font family. When neither this nor <see cref="FontFamily"/> is set, the theme title font is used.</summary>
    public string? TitleFontFamily {
        get => _titleFontFamily ?? (_fontFamilySpecified ? null : Theme.ChartStyle.TitleFont.Family);
        init => _titleFontFamily = string.IsNullOrWhiteSpace(value) ? null : value;
    }

    /// <summary>Chart title font size. Must be greater than zero.</summary>
    public OfficeLength TitleFontSize {
        get => _titleFontSize;
        init {
            if (value <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(TitleFontSize), "Chart style sizes must be greater than zero.");
            _titleFontSize = value;
        }
    }

    /// <summary>Optional chart title font style.</summary>
    public OfficeFontStyle? TitleFontStyle { get; init; }

    /// <summary>Optional plot area fill.</summary>
    public OfficeColor? PlotAreaBackgroundColor {
        get => _plotAreaBackgroundColor;
        init {
            _plotAreaBackgroundColor = value;
            PlotAreaFill = null;
        }
    }

    private readonly OfficeColor? _plotAreaBackgroundColor;

    /// <summary>The gradient, pattern or picture of the plot area, which a new <see cref="PlotAreaBackgroundColor"/> replaces.</summary>
    internal OfficeChartPointStyle? PlotAreaFill { get; init; }

    /// <summary>Optional plot area border color.</summary>
    public OfficeColor? PlotAreaBorderColor { get; init; }

    /// <summary>Optional chart border width, greater than zero when set.</summary>
    public OfficeLength? ChartBorderWidth {
        get => _chartBorderWidth;
        init {
            OfficeChartStyleBounds.ValidateLineWidth(value, nameof(ChartBorderWidth));
            _chartBorderWidth = value;
        }
    }

    /// <summary>Optional plot area border width, greater than zero when set.</summary>
    public OfficeLength? PlotAreaBorderWidth {
        get => _plotAreaBorderWidth;
        init {
            OfficeChartStyleBounds.ValidateLineWidth(value, nameof(PlotAreaBorderWidth));
            _plotAreaBorderWidth = value;
        }
    }

    /// <summary>Optional chart border dash style.</summary>
    public OfficeStrokeDashStyle? ChartBorderDashStyle { get; init; }

    /// <summary>Optional plot area border dash style.</summary>
    public OfficeStrokeDashStyle? PlotAreaBorderDashStyle { get; init; }

    /// <summary>Whether cartesian gridlines should be rendered.</summary>
    public bool ShowGridlines { get; init; } = true;

    /// <summary>Optional category axis major-gridline visibility override.</summary>
    public bool? ShowCategoryGridlines { get; init; }

    /// <summary>Optional value axis major-gridline visibility override.</summary>
    public bool? ShowValueGridlines { get; init; }

    /// <summary>Optional category axis minor-gridline visibility override.</summary>
    public bool? ShowCategoryMinorGridlines { get; init; }

    /// <summary>Optional value axis minor-gridline visibility override.</summary>
    public bool? ShowValueMinorGridlines { get; init; }

    /// <summary>Optional axis line width, greater than zero when set.</summary>
    public OfficeLength? AxisLineWidth {
        get => _axisLineWidth;
        init {
            OfficeChartStyleBounds.ValidateLineWidth(value, nameof(AxisLineWidth));
            _axisLineWidth = value;
        }
    }

    /// <summary>Optional category axis line width override, greater than zero when set.</summary>
    public OfficeLength? CategoryAxisLineWidth {
        get => _categoryAxisLineWidth;
        init {
            OfficeChartStyleBounds.ValidateLineWidth(value, nameof(CategoryAxisLineWidth));
            _categoryAxisLineWidth = value;
        }
    }

    /// <summary>Optional value axis line width override, greater than zero when set.</summary>
    public OfficeLength? ValueAxisLineWidth {
        get => _valueAxisLineWidth;
        init {
            OfficeChartStyleBounds.ValidateLineWidth(value, nameof(ValueAxisLineWidth));
            _valueAxisLineWidth = value;
        }
    }

    /// <summary>Gridline width. Must be greater than zero.</summary>
    public OfficeLength GridlineWidth {
        get => _gridlineWidth;
        init {
            if (value <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(GridlineWidth), "Chart style sizes must be greater than zero.");
            _gridlineWidth = value;
        }
    }

    /// <summary>Optional category axis major-gridline width override, greater than zero when set.</summary>
    public OfficeLength? CategoryGridlineWidth {
        get => _categoryGridlineWidth;
        init {
            OfficeChartStyleBounds.ValidateLineWidth(value, nameof(CategoryGridlineWidth));
            _categoryGridlineWidth = value;
        }
    }

    /// <summary>Optional value axis major-gridline width override, greater than zero when set.</summary>
    public OfficeLength? ValueGridlineWidth {
        get => _valueGridlineWidth;
        init {
            OfficeChartStyleBounds.ValidateLineWidth(value, nameof(ValueGridlineWidth));
            _valueGridlineWidth = value;
        }
    }

    /// <summary>Optional category axis minor-gridline width override, greater than zero when set.</summary>
    public OfficeLength? CategoryMinorGridlineWidth {
        get => _categoryMinorGridlineWidth;
        init {
            OfficeChartStyleBounds.ValidateLineWidth(value, nameof(CategoryMinorGridlineWidth));
            _categoryMinorGridlineWidth = value;
        }
    }

    /// <summary>Optional value axis minor-gridline width override, greater than zero when set.</summary>
    public OfficeLength? ValueMinorGridlineWidth {
        get => _valueMinorGridlineWidth;
        init {
            OfficeChartStyleBounds.ValidateLineWidth(value, nameof(ValueMinorGridlineWidth));
            _valueMinorGridlineWidth = value;
        }
    }

    /// <summary>Optional axis line dash style.</summary>
    public OfficeStrokeDashStyle? AxisLineDashStyle { get; init; }

    /// <summary>Optional category axis line dash style override.</summary>
    public OfficeStrokeDashStyle? CategoryAxisLineDashStyle { get; init; }

    /// <summary>Optional value axis line dash style override.</summary>
    public OfficeStrokeDashStyle? ValueAxisLineDashStyle { get; init; }

    /// <summary>Optional gridline dash style.</summary>
    public OfficeStrokeDashStyle? GridlineDashStyle { get; init; }

    /// <summary>Optional category axis major-gridline dash style override.</summary>
    public OfficeStrokeDashStyle? CategoryGridlineDashStyle { get; init; }

    /// <summary>Optional value axis major-gridline dash style override.</summary>
    public OfficeStrokeDashStyle? ValueGridlineDashStyle { get; init; }

    /// <summary>Optional category axis minor-gridline dash style override.</summary>
    public OfficeStrokeDashStyle? CategoryMinorGridlineDashStyle { get; init; }

    /// <summary>Optional value axis minor-gridline dash style override.</summary>
    public OfficeStrokeDashStyle? ValueMinorGridlineDashStyle { get; init; }

    /// <summary>Whether the chart background fill should be rendered.</summary>
    public bool ShowBackground { get; init; } = true;

    /// <summary>Whether the chart border should be rendered.</summary>
    public bool ShowBorder { get; init; } = true;

    /// <summary>Gets a palette color for the zero-based series or slice index, repeating the palette as needed.</summary>
    public OfficeColor GetSeriesColor(int index) {
        int count = SeriesPalette.Count;
        int normalized = (int)(Math.Abs((long)index) % count);
        return SeriesPalette[normalized];
    }

    private static IReadOnlyList<OfficeColor> CreateDefaultPalette() {
        var colors = new List<OfficeColor>();
        foreach (OfficeColor color in Theme.ChartStyle.SeriesPalette) colors.Add(color.Resolve(Theme));
        return new ReadOnlyCollection<OfficeColor>(colors);
    }
}
