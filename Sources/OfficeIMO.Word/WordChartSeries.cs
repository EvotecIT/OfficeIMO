namespace OfficeIMO.Word;

/// <summary>Cached chart series data read from a native chart.</summary>
internal sealed class WordChartSeries {
    private readonly OfficeSeries _snapshot;

    internal WordChartSeries(OfficeSeries snapshot) => _snapshot = snapshot;

    /// <summary>The series display name.</summary>
    public string Name => _snapshot.Name;
    /// <summary>Y values or category values.</summary>
    public IReadOnlyList<double> Values => _snapshot.Values;
    /// <summary>Optional X values for scatter charts.</summary>
    public IReadOnlyList<double>? XValues => _snapshot.XValues;
    /// <summary>Optional explicit series color.</summary>
    public OfficeColor? Color => _snapshot.Color;
    /// <summary>Optional explicit point colors.</summary>
    public IReadOnlyList<OfficeColor?>? PointColors => _snapshot.PointColors;
    /// <summary>Point fill, hatch, and outline overrides.</summary>
    public IReadOnlyList<OfficeIMO.OfficeChartPointStyle?>? PointStyles => _snapshot.PointStyles;

    /// <summary>The series as shared chart data.</summary>
    public OfficeSeries ToOfficeSeries() => _snapshot;
}
