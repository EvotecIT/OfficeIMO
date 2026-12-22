namespace OfficeIMO.Email;

/// <summary>Selects the property a writer keeps when a collection holds several with the same key.</summary>
internal static class MapiPropertySelection {
    /// <summary>Returns the last property for each key, in ascending key order.</summary>
    internal static List<MapiProperty> LastByKey(IReadOnlyList<MapiProperty> properties, Func<MapiProperty, uint> selectKey) {
        var order = new ulong[properties.Count];
        for (int index = 0; index < order.Length; index++) {
            order[index] = ((ulong)selectKey(properties[index]) << 32) | (uint)index;
        }
        Array.Sort(order);
        var selected = new List<MapiProperty>(order.Length);
        for (int index = 0; index < order.Length; index++) {
            if (index + 1 < order.Length && order[index] >> 32 == order[index + 1] >> 32) continue;
            selected.Add(properties[(int)(uint)order[index]]);
        }
        return selected;
    }

    internal static List<MapiProperty> LastByPropertyId(IReadOnlyList<MapiProperty> properties) =>
        LastByKey(properties, property => property.PropertyId);
}

/// <summary>
/// Compares named-property identities the way they are stored: names that differ only in case are separate entries.
/// </summary>
internal sealed class MapiStoredNameComparer : IEqualityComparer<MapiNamedProperty> {
    internal static MapiStoredNameComparer Instance { get; } = new MapiStoredNameComparer();

    public bool Equals(MapiNamedProperty? left, MapiNamedProperty? right) => ReferenceEquals(left, right) ||
        left != null && right != null && left.PropertySet == right.PropertySet && left.LocalId == right.LocalId &&
        string.Equals(left.Name, right.Name, StringComparison.Ordinal);

    public int GetHashCode(MapiNamedProperty name) => unchecked((name.PropertySet.GetHashCode() * 397) ^
        (name.Name == null ? name.LocalId.GetValueOrDefault().GetHashCode() : StringComparer.Ordinal.GetHashCode(name.Name)));
}
