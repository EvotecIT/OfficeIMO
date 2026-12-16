namespace OfficeIMO;

public sealed partial record OfficeChartLayout {
    /// <summary>Whether outside radial labels connect to their slices.</summary>
    public bool ShowDataLabelLeaderLines { get; init; } = true;
}
