namespace OfficeIMO.IWork;

// iWork stores lengths as float points. The model keeps those values so files round-trip unchanged and converts only at the
// public OfficeLength properties. Read values beyond the OfficeLength range saturate rather than throw from a getter.
internal static class IWorkUnits {
    private const double EmusPerPoint = 12_700D;

    internal static OfficeLength FromPoints(double value) {
        if (double.IsNaN(value)) return OfficeLength.Zero;
        double emus = value * EmusPerPoint;
        if (emus >= long.MaxValue) return OfficeLength.Emus(long.MaxValue);
        if (emus <= long.MinValue) return OfficeLength.Emus(long.MinValue);
        return OfficeLength.Points(value);
    }

    internal static OfficeLength? FromPoints(double? value) => value.HasValue ? FromPoints(value.Value) : null;

    internal static float ToPoints(OfficeLength value) => (float)value.ToPoints();

    internal static float ToPoints(OfficeLength? value, float fallback) => value.HasValue ? ToPoints(value.Value) : fallback;
}
