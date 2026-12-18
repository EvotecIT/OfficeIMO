namespace OfficeIMO.OneNote;

// OneNote stores layout in half-inches (one half-inch is 457,200 EMUs) and font sizes in points. The model keeps the stored
// values so files round-trip unchanged and converts only at the public OfficeLength properties.
internal static class OneNoteUnits {
    private const double EmusPerHalfInch = 457_200D;
    private const double EmusPerPoint = 12_700D;

    // Halving is exact in binary, so the half-inch value converts through inches without rounding drift.
    internal static OfficeLength? FromHalfInches(double? value) => value.HasValue ? Saturate(value.Value * EmusPerHalfInch) ?? OfficeLength.Inches(value.Value / 2D) : null;

    internal static IReadOnlyList<OfficeLength> FromHalfInchList(List<double> values) {
        var lengths = new OfficeLength[values.Count];
        for (int index = 0; index < lengths.Length; index++) lengths[index] = FromHalfInches(values[index])!.Value;
        return lengths;
    }

    internal static void SetHalfInchList(List<double> target, IReadOnlyList<OfficeLength>? values, string parameterName) {
        if (values == null) throw new ArgumentNullException(parameterName);
        var converted = new double[values.Count];
        for (int index = 0; index < converted.Length; index++) converted[index] = ToHalfInches(values[index])!.Value;
        target.Clear();
        target.AddRange(converted);
    }

    internal static double? ToHalfInches(OfficeLength? value) => value.HasValue ? value.Value.ToEmus() / EmusPerHalfInch : null;

    internal static OfficeLength? FromPoints(double? value) => value.HasValue ? Saturate(value.Value * EmusPerPoint) ?? OfficeLength.Points(value.Value) : null;

    // Read values outside the OfficeLength range saturate rather than throw from a getter.
    private static OfficeLength? Saturate(double emus) {
        if (double.IsNaN(emus)) return OfficeLength.Zero;
        if (emus >= long.MaxValue) return OfficeLength.Emus(long.MaxValue);
        if (emus <= long.MinValue) return OfficeLength.Emus(long.MinValue);
        return null;
    }

    internal static double? ToPoints(OfficeLength? value) => value.HasValue ? value.Value.ToPoints() : null;
}

// A live view over a list of stored half-inch values, so callers edit lengths while the model keeps the file's numbers.
