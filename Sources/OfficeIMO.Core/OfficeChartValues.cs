namespace OfficeIMO;

/// <summary>Converts point-based chart measurements read from native formats into the shared chart contract.</summary>
internal static class OfficeChartValues {
    /// <summary>Returns the length for a point measurement, or null when the source has none.</summary>
    internal static OfficeLength? Points(double? points) => points is double value ? OfficeLength.Points(value) : null;

    /// <summary>Returns the value when the source has one, otherwise the fallback.</summary>
    internal static T Or<T>(T? value, T fallback) where T : struct => value ?? fallback;
}
