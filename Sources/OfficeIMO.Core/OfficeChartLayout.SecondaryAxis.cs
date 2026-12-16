namespace OfficeIMO;

public sealed partial record OfficeChartLayout {
    /// <summary>Independent secondary value-axis scale and format, or automatic settings when absent.</summary>
    public OfficeChartValueAxisLayout? SecondaryValueAxis { get; init; }
}
