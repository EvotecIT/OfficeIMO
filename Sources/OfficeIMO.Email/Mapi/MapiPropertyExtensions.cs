namespace OfficeIMO.Email;

/// <summary>Looks up MAPI properties by key. <see cref="MapiKnownProperties"/> has the documented ones; create a key for any other.</summary>
public static class MapiPropertyExtensions {
    /// <summary>Finds the last property matching a typed key's identity and accepted wire types.</summary>
    public static MapiProperty? GetMapiProperty(this IEnumerable<MapiProperty> properties, MapiPropertyKey key) {
        ArgumentNullException.ThrowIfNull(properties);
        ArgumentNullException.ThrowIfNull(key);
        return FindLast(properties, key, requireAcceptedType: true);
    }

    /// <summary>Finds the last property matching a typed key's identity without checking its wire type.</summary>
    internal static MapiProperty? GetRawMapiProperty(this IEnumerable<MapiProperty> properties, MapiPropertyKey key) {
        ArgumentNullException.ThrowIfNull(properties);
        ArgumentNullException.ThrowIfNull(key);
        return FindLast(properties, key, requireAcceptedType: false);
    }

    /// <summary>Attempts to read a property using a typed key.</summary>
    public static bool TryGetMapiValue<T>(this IEnumerable<MapiProperty> properties, MapiPropertyKey<T> key,
        out T? value) {
        MapiProperty? property = GetMapiProperty(properties, key);
        if (property == null) {
            value = default;
            return false;
        }
        return MapiValueConverter.TryConvert(property.Value, out value);
    }

    /// <summary>Reads a typed property, or the managed default when it is absent or incompatible.</summary>
    public static T? GetMapiValueOrDefault<T>(this IEnumerable<MapiProperty> properties, MapiPropertyKey<T> key) {
        return TryGetMapiValue(properties, key, out T? value) ? value : default;
    }

    /// <summary>Reads a value-type property, or null when it is absent or incompatible.</summary>
    internal static T? GetNullableMapiValue<T>(this IEnumerable<MapiProperty> properties, MapiPropertyKey<T> key)
        where T : struct {
        return TryGetMapiValue(properties, key, out T value) ? value : (T?)null;
    }

    /// <summary>Finds the last standard property with the specified property identifier.</summary>
    internal static MapiProperty? GetMapiProperty(this IEnumerable<MapiProperty> properties, ushort propertyId) {
        ArgumentNullException.ThrowIfNull(properties);
        if (properties is IReadOnlyList<MapiProperty> list) {
            for (int index = list.Count - 1; index >= 0; index--) {
                MapiProperty property = list[index];
                if (property.Name == null && property.PropertyId == propertyId) return property;
            }
            return null;
        }
        MapiProperty? last = null;
        foreach (MapiProperty property in properties) {
            if (property.Name == null && property.PropertyId == propertyId) last = property;
        }
        return last;
    }

    // Projections look up dozens of properties per message, so a list is searched without a delegate per lookup.
    private static MapiProperty? FindLast(IEnumerable<MapiProperty> properties, MapiPropertyKey key,
        bool requireAcceptedType) {
        if (properties is List<MapiProperty> known) {
            ushort? standardId = key.PropertyId;
            for (int index = known.Count - 1; index >= 0; index--) {
                MapiProperty property = known[index];
                if (standardId.HasValue && property != null && property.PropertyId != standardId.GetValueOrDefault()) continue;
                if (requireAcceptedType ? key.Matches(property!) : key.MatchesIdentity(property!)) return property;
            }
            return null;
        }
        if (properties is IReadOnlyList<MapiProperty> list) {
            for (int index = list.Count - 1; index >= 0; index--) {
                MapiProperty property = list[index];
                if (requireAcceptedType ? key.Matches(property) : key.MatchesIdentity(property)) return property;
            }
            return null;
        }
        MapiProperty? last = null;
        foreach (MapiProperty property in properties) {
            if (requireAcceptedType ? key.Matches(property) : key.MatchesIdentity(property)) last = property;
        }
        return last;
    }

    /// <summary>Finds the last numeric named property with the specified canonical identity.</summary>
    internal static MapiProperty? GetMapiProperty(this IEnumerable<MapiProperty> properties,
        Guid propertySet, uint localId) {
        ArgumentNullException.ThrowIfNull(properties);
        return properties.LastOrDefault(property => property.Name?.PropertySet == propertySet &&
            property.Name.LocalId == localId);
    }

    /// <summary>Finds the last string named property with the specified canonical identity.</summary>
    internal static MapiProperty? GetMapiProperty(this IEnumerable<MapiProperty> properties,
        Guid propertySet, string name) {
        ArgumentNullException.ThrowIfNull(properties);
        ArgumentNullException.ThrowIfNull(name);
        return properties.LastOrDefault(property => property.Name?.PropertySet == propertySet &&
            string.Equals(property.Name.Name, name, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Gets a typed standard property value, or the default value when it is absent or has another type.</summary>
    internal static T? GetMapiValue<T>(this IEnumerable<MapiProperty> properties, ushort propertyId) {
        MapiProperty? property = GetMapiProperty(properties, propertyId);
        return property?.Value is T value ? value : default;
    }

    /// <summary>Gets a typed numeric named property value, or the default value when it is absent or has another type.</summary>
    internal static T? GetMapiValue<T>(this IEnumerable<MapiProperty> properties, Guid propertySet, uint localId) {
        MapiProperty? property = GetMapiProperty(properties, propertySet, localId);
        return property?.Value is T value ? value : default;
    }

    /// <summary>Gets a typed string named property value, or the default value when it is absent or has another type.</summary>
    internal static T? GetMapiValue<T>(this IEnumerable<MapiProperty> properties, Guid propertySet, string name) {
        MapiProperty? property = GetMapiProperty(properties, propertySet, name);
        return property?.Value is T value ? value : default;
    }
}
