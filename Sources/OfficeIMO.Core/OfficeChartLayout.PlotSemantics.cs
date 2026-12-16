namespace OfficeIMO;

public sealed partial record OfficeChartLayout {
    private OfficeChartBlankDisplay _blankDisplay = OfficeChartBlankDisplay.Gap;
    private OfficeChartAxisCrossingPosition _horizontalAxisCrossingPosition = OfficeChartAxisCrossingPosition.AutoZero;
    private OfficeChartAxisCrossingPosition _verticalAxisCrossingPosition = OfficeChartAxisCrossingPosition.AutoZero;
    private double? _horizontalAxisCrossesAt;
    private double? _verticalAxisCrossesAt;
    private double? _horizontalAxisLogBase;
    private double? _verticalAxisLogBase;

    /// <summary>How line, scatter and radar series show missing values: a break in the line, a line joining the
    /// neighbouring points, or a point at zero. Area series always draw missing values at zero, and bars leave
    /// their slot empty unless this is <see cref="OfficeChartBlankDisplay.Zero"/>.</summary>
    /// <remarks>A missing value is a non-finite entry (for example <see cref="double.NaN"/>) in <see cref="OfficeSeries.Values"/>.</remarks>
    public OfficeChartBlankDisplay BlankDisplay {
        get => _blankDisplay;
        init {
            if (!Enum.IsDefined(typeof(OfficeChartBlankDisplay), value))
                throw new ArgumentOutOfRangeException(nameof(BlankDisplay));
            _blankDisplay = value;
        }
    }

    /// <summary>Physical crossing side for the horizontal axis.</summary>
    public OfficeChartAxisCrossingPosition HorizontalAxisCrossingPosition {
        get => _horizontalAxisCrossingPosition;
        init => _horizontalAxisCrossingPosition = ValidateCrossing(value, nameof(HorizontalAxisCrossingPosition));
    }

    /// <summary>Physical crossing side for the vertical axis.</summary>
    public OfficeChartAxisCrossingPosition VerticalAxisCrossingPosition {
        get => _verticalAxisCrossingPosition;
        init => _verticalAxisCrossingPosition = ValidateCrossing(value, nameof(VerticalAxisCrossingPosition));
    }

    /// <summary>Value on the vertical axis at which the horizontal axis crosses it, or null to use
    /// <see cref="HorizontalAxisCrossingPosition"/>. When the vertical axis is a category axis the value is a
    /// one-based category number.</summary>
    public double? HorizontalAxisCrossesAt {
        get => _horizontalAxisCrossesAt;
        init => _horizontalAxisCrossesAt = ValidateFinite(value, nameof(HorizontalAxisCrossesAt));
    }

    /// <summary>Value on the horizontal axis at which the vertical axis crosses it, or null to use
    /// <see cref="VerticalAxisCrossingPosition"/>. When the horizontal axis is a category axis the value is a
    /// one-based category number.</summary>
    public double? VerticalAxisCrossesAt {
        get => _verticalAxisCrossesAt;
        init => _verticalAxisCrossesAt = ValidateFinite(value, nameof(VerticalAxisCrossesAt));
    }

    /// <summary>Whether data labels are drawn for values beyond the value-axis maximum. When false, as Office
    /// writes by default, a point clipped at an explicit maximum has no label.</summary>
    public bool ShowDataLabelsOverMaximum { get; init; } = true;

    /// <summary>Whether a chart with a single bar, column, line, radar or scatter series gives each point its own
    /// palette colour and lists the categories in the legend, as Office's "Vary colors by point" does.</summary>
    /// <remarks>Explicit point colours and styles still win. Charts with more than one series ignore the setting.</remarks>
    public bool VaryColorsByPoint { get; init; }

    /// <summary>Logarithm base of the physical horizontal value axis from 2 to 1000, or null for a linear scale.</summary>
    /// <remarks>Applies to the value axis of a horizontal bar chart and to the X axis of a scatter chart.
    /// Values that are zero or negative cannot be placed on a logarithmic axis and are not drawn.</remarks>
    public double? HorizontalAxisLogBase {
        get => _horizontalAxisLogBase;
        init => _horizontalAxisLogBase = ValidateLogBase(value, nameof(HorizontalAxisLogBase));
    }

    /// <summary>Logarithm base of the physical vertical value axis from 2 to 1000, or null for a linear scale.</summary>
    /// <remarks>Values that are zero or negative cannot be placed on a logarithmic axis and are not drawn.</remarks>
    public double? VerticalAxisLogBase {
        get => _verticalAxisLogBase;
        init => _verticalAxisLogBase = ValidateLogBase(value, nameof(VerticalAxisLogBase));
    }

    /// <summary>Whether the physical horizontal value axis runs from its maximum on the left to its minimum on the right.</summary>
    public bool ReverseHorizontalValueAxis { get; init; }

    /// <summary>Whether the physical vertical value axis runs from its maximum at the bottom to its minimum at the top.</summary>
    public bool ReverseVerticalValueAxis { get; init; }

    /// <summary>Copies the layout with one value axis's bounds, units and perpendicular crossing restated in the
    /// renderer's linear plotting space. The log base and direction flags stay set so labels can be restated back.</summary>
    internal OfficeChartLayout WithPlottingScale(bool horizontal, double? minimum, double? maximum,
        double? majorUnit, double? minorUnit, OfficeChartAxisCrossingPosition crossing, double? crossesAt) {
        var copy = this with { };
        if (horizontal) {
            copy._horizontalAxisMinimum = minimum; copy._horizontalAxisMaximum = maximum;
            copy._horizontalAxisMajorUnit = majorUnit; copy._horizontalAxisMinorUnit = minorUnit;
            copy._verticalAxisCrossingPosition = crossing; copy._verticalAxisCrossesAt = crossesAt;
        } else {
            copy._verticalAxisMinimum = minimum; copy._verticalAxisMaximum = maximum;
            copy._verticalAxisMajorUnit = majorUnit; copy._verticalAxisMinorUnit = minorUnit;
            copy._horizontalAxisCrossingPosition = crossing; copy._horizontalAxisCrossesAt = crossesAt;
        }
        return copy;
    }

    private static double? ValidateLogBase(double? value, string name) {
        if (value.HasValue && (double.IsNaN(value.Value) || value.Value < 2D || value.Value > 1000D))
            throw new ArgumentOutOfRangeException(name, "A logarithmic axis base must be from 2 to 1000.");
        return value;
    }

    private static OfficeChartAxisCrossingPosition ValidateCrossing(OfficeChartAxisCrossingPosition value, string name) {
        if (!Enum.IsDefined(typeof(OfficeChartAxisCrossingPosition), value))
            throw new ArgumentOutOfRangeException(name);
        return value;
    }

    /// <summary>Hand-set plot-area rectangle, or null for the automatic layout.</summary>
    public OfficeChartManualLayout? PlotAreaLayout { get; init; }

    /// <summary>Hand-set chart-title position, or null for the automatic layout.</summary>
    public OfficeChartManualLayout? TitleLayout { get; init; }

    /// <summary>Hand-set legend position and size, or null for the automatic layout.</summary>
    public OfficeChartManualLayout? LegendLayout { get; init; }
}
