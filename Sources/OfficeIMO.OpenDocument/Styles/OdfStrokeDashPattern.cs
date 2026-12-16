namespace OfficeIMO.OpenDocument;

/// <summary>An ODF dash pattern with up to two repeated dash lengths and a uniform gap.</summary>
public sealed class OdfStrokeDashPattern {
    /// <summary>Creates a pattern. Lengths are absolute or a percentage of the stroke width.</summary>
    /// <param name="dashCount">First sequence count, from zero to 1024.</param>
    /// <param name="dashLength">First sequence dash length; zero is allowed.</param>
    /// <param name="distance">Positive gap between dashes, excluding caps.</param>
    /// <param name="secondDashCount">Second sequence count; the total count must be between one and 1024.</param>
    /// <param name="secondDashLength">Second sequence dash length, required when its count is positive.</param>
    /// <param name="roundCaps">Use round caps when the shape has no explicit cap override.</param>
    public OdfStrokeDashPattern(int dashCount, OdfDashLength dashLength, OdfDashLength distance,
        int secondDashCount = 0, OdfDashLength? secondDashLength = null, bool roundCaps = false) {
        ArgumentOutOfRangeException.ThrowIfNegative(dashCount);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(dashCount, 1024);
        if (secondDashCount < 0 || secondDashCount > 1024 || dashCount + secondDashCount is < 1 or > 1024)
            throw new ArgumentOutOfRangeException(nameof(secondDashCount));
        ValidateMetric(dashLength, false, nameof(dashLength));
        ValidateMetric(distance, true, nameof(distance));
        if (secondDashCount > 0 && !secondDashLength.HasValue) throw new ArgumentException("The second sequence needs a dash length.", nameof(secondDashLength));
        if (secondDashLength.HasValue) ValidateMetric(secondDashLength.Value, false, nameof(secondDashLength));
        DashCount = dashCount; DashLength = dashLength; Distance = distance;
        SecondDashCount = secondDashCount; SecondDashLength = secondDashLength; RoundCaps = roundCaps;
    }
    /// <summary>Number of dashes in the first sequence.</summary>
    public int DashCount { get; }
    /// <summary>First dash length, excluding caps.</summary>
    public OdfDashLength DashLength { get; }
    /// <summary>Gap between adjacent dashes, excluding caps.</summary>
    public OdfDashLength Distance { get; }
    /// <summary>Number of dashes in the second sequence.</summary>
    public int SecondDashCount { get; }
    /// <summary>Second dash length, excluding caps.</summary>
    public OdfDashLength? SecondDashLength { get; }
    /// <summary>Whether the definition supplies round caps when the shape does not override them.</summary>
    public bool RoundCaps { get; }

    internal double[] Resolve(double strokeWidth) {
        var result = new double[(DashCount + SecondDashCount) * 2];
        double first = DashLength.ToPoints(strokeWidth), second = SecondDashLength.HasValue ? SecondDashLength.Value.ToPoints(strokeWidth) : 0;
        double gap = Distance.ToPoints(strokeWidth);
        for (int i = 0; i < result.Length / 2; i++) { result[i * 2] = i < DashCount ? first : second; result[i * 2 + 1] = gap; }
        return result;
    }
    private static void ValidateMetric(OdfDashLength value, bool positive, string parameter) {
        double points = value.ToPoints(1);
        if (double.IsNaN(points) || double.IsInfinity(points) || (positive ? points <= 0 : points < 0))
            throw new ArgumentOutOfRangeException(parameter, "Dash lengths must be finite and nonnegative; gaps must be positive.");
    }
}
