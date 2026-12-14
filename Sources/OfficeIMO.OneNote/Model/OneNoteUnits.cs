namespace OfficeIMO.OneNote;

// OneNote stores layout in half-inches (one half-inch is 457,200 EMUs) and font sizes in points. The model keeps the stored
// values so files round-trip unchanged and converts only at the public OfficeLength properties.
internal static class OneNoteUnits {
    private const double EmusPerHalfInch = 457_200D;
    private const double EmusPerPoint = 12_700D;

    // Halving is exact in binary, so the half-inch value converts through inches without rounding drift.
    internal static OfficeLength? FromHalfInches(double? value) => value.HasValue ? Saturate(value.Value * EmusPerHalfInch) ?? OfficeLength.Inches(value.Value / 2D) : null;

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
internal sealed class OneNoteHalfInchList : IList<OfficeLength> {
    private readonly IList<double> _values;

    internal OneNoteHalfInchList(IList<double> values) => _values = values;

    public OfficeLength this[int index] {
        get => OneNoteUnits.FromHalfInches(_values[index])!.Value;
        set => _values[index] = OneNoteUnits.ToHalfInches(value)!.Value;
    }

    public int Count => _values.Count;

    public bool IsReadOnly => false;

    public void Add(OfficeLength item) => _values.Add(OneNoteUnits.ToHalfInches(item)!.Value);

    public void Clear() => _values.Clear();

    public bool Contains(OfficeLength item) => IndexOf(item) >= 0;

    public void CopyTo(OfficeLength[] array, int arrayIndex) {
        if (array == null) throw new ArgumentNullException(nameof(array));
        for (int index = 0; index < _values.Count; index++) array[arrayIndex + index] = this[index];
    }

    public IEnumerator<OfficeLength> GetEnumerator() {
        for (int index = 0; index < _values.Count; index++) yield return this[index];
    }

    System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();

    public int IndexOf(OfficeLength item) {
        for (int index = 0; index < _values.Count; index++) {
            if (this[index] == item) return index;
        }
        return -1;
    }

    public void Insert(int index, OfficeLength item) => _values.Insert(index, OneNoteUnits.ToHalfInches(item)!.Value);

    public bool Remove(OfficeLength item) {
        int index = IndexOf(item);
        if (index < 0) return false;
        _values.RemoveAt(index);
        return true;
    }

    public void RemoveAt(int index) => _values.RemoveAt(index);
}
