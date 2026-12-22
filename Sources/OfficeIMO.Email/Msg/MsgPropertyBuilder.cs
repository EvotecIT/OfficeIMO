namespace OfficeIMO.Email;

internal sealed class MsgPropertyBuilder {
    private readonly List<MapiProperty> _properties;
    private readonly MapiPropertyBag _bag;
    // One bit per hashed identity ever added. A projection sets about a hundred keys, and most of them are new, so a clear
    // bit saves searching the list. A set bit only means that the list has to be searched.
    private readonly ulong[] _added = new ulong[16];

    internal MsgPropertyBuilder(IEnumerable<MapiProperty> source) {
        // Room for the properties a projection usually adds, so that the list does not grow in small steps.
        _properties = new List<MapiProperty>((source as ICollection<MapiProperty>)?.Count + 24 ?? 24);
        foreach (MapiProperty property in source) {
            _properties.Add(Clone(property));
            MarkAdded(property.PropertyId, property.Name);
        }
        _bag = new MapiPropertyBag(_properties);
    }

    internal IReadOnlyList<MapiProperty> Properties => _properties;

    internal void Set(MapiPropertyKey key, object? value) {
        ArgumentNullException.ThrowIfNull(key);
        if (value == null) {
            Remove(key);
            if (!key.IsNamed && (key.PreferredType == MapiPropertyType.Object ||
                key.PreferredType == MapiPropertyType.Null)) {
                _properties.Add(new MapiProperty(key.PropertyId!.Value, key.PreferredType));
                MarkAdded(key.PropertyId.Value, null);
            }
            return;
        }
        SetValue(key, value, key.PreferredType, null);
    }

    internal void Set(MapiPropertyKey key, MapiPropertyType wireType, object? value) {
        Set(key, wireType, value, null);
    }

    internal void Set(MapiPropertyKey key, MapiPropertyType wireType, object? value, uint? flags) {
        ArgumentNullException.ThrowIfNull(key);
        if (value == null) {
            if (wireType == MapiPropertyType.Object || wireType == MapiPropertyType.Null) {
                _bag.SetNull(key, wireType, flags);
                MarkAdded(key.PropertyId ?? 0, key.Name);
            } else {
                Remove(key);
            }
            return;
        }
        SetValue(key, value, wireType, flags);
    }

    internal void SetDefault(MapiPropertyKey key, object value) {
        ArgumentNullException.ThrowIfNull(key);
        if (MayExist(key) && _bag.FindRaw(key) != null) return;
        SetValue(key, value, key.PreferredType, null);
    }

    internal void Remove(MapiPropertyKey key) {
        if (MayExist(key)) _bag.Remove(key);
    }

    private void SetValue(MapiPropertyKey key, object value, MapiPropertyType wireType, uint? flags) {
        _bag.SetValue(key, value, wireType, flags, MayExist(key));
        MarkAdded(key.PropertyId ?? 0, key.Name);
    }

    private bool MayExist(MapiPropertyKey key) {
        int bit = GetBit(key.PropertyId ?? 0, key.Name);
        return (_added[bit >> 6] & (1UL << bit)) != 0;
    }

    private void MarkAdded(ushort propertyId, MapiNamedProperty? name) {
        int bit = GetBit(propertyId, name);
        _added[bit >> 6] |= 1UL << bit;
    }

    // A named property is identified by its name alone, whatever ID it is mapped to.
    private static int GetBit(ushort propertyId, MapiNamedProperty? name) {
        int hash = name == null ? propertyId : name.GetHashCode();
        return (hash ^ (hash >> 10)) & 1023;
    }

    private static MapiProperty Clone(MapiProperty property) {
        return new MapiProperty(property.PropertyId, property.PropertyType, property.Value, property.Flags, property.Name) {
            RawData = property.RawData == null ? null : (byte[])property.RawData.Clone()
        };
    }
}
