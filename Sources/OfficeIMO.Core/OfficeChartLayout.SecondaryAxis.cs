namespace OfficeIMO;

public sealed partial record OfficeChartLayout {
    /// <summary>Independent secondary value-axis scale and format, or automatic settings when absent.</summary>
    public OfficeChartValueAxisLayout? SecondaryValueAxis { get; init; }

    /// <summary>The text of the primary value axis read from a file; null gives it the axis text of this layout.</summary>
    internal OfficeChartAxisText? ValueAxisText { get; init; }

    /// <summary>The unit shown beside the horizontal value axis read from a file; null draws <see cref="HorizontalAxisDisplayUnitLabel"/> in the axis text.</summary>
    internal OfficeChartUnitLabel? HorizontalUnit { get; init; }

    /// <summary>The unit shown beside the vertical value axis read from a file; null draws <see cref="VerticalAxisDisplayUnitLabel"/> in the axis text.</summary>
    internal OfficeChartUnitLabel? VerticalUnit { get; init; }
}
