using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

internal sealed class PstNamedPropertyMap {
    private readonly Dictionary<ushort, MapiNamedProperty> _properties;

    private PstNamedPropertyMap(Dictionary<ushort, MapiNamedProperty> properties) => _properties = properties;

    internal static PstNamedPropertyMap Empty { get; } = new(new Dictionary<ushort, MapiNamedProperty>());

    internal void Apply(IReadOnlyList<MapiProperty> properties) {
        for (int index = 0; index < properties.Count; index++) {
            MapiProperty property = properties[index];
            if (property.PropertyId >= 0x8000 &&
                _properties.TryGetValue(property.PropertyId, out MapiNamedProperty? name)) {
                property.Name = name;
            }
        }
    }

    internal bool TryGetPropertyId(Guid propertySet, uint localId, out ushort propertyId) {
        foreach (KeyValuePair<ushort, MapiNamedProperty> pair in _properties) {
            if (pair.Value.PropertySet == propertySet && pair.Value.LocalId == localId) {
                propertyId = pair.Key;
                return true;
            }
        }
        propertyId = 0;
        return false;
    }

    internal bool TryGetPropertyId(MapiPropertyKey key, out ushort propertyId) {
        ArgumentNullException.ThrowIfNull(key);
        if (key.Name == null) {
            propertyId = 0;
            return false;
        }
        foreach (KeyValuePair<ushort, MapiNamedProperty> pair in _properties) {
            if (key.Name.Equals(pair.Value)) {
                propertyId = pair.Key;
                return true;
            }
        }
        propertyId = 0;
        return false;
    }

    internal static PstNamedPropertyMap Read(IEnumerable<MapiProperty> properties,
        IList<EmailDiagnostic> diagnostics, string location) =>
        new(MapiNamedPropertyStreams.Read(GetBytes(properties, MapiKnownProperties.PidTag.NameidStreamEntry),
            GetBytes(properties, MapiKnownProperties.PidTag.NameidStreamGuid),
            GetBytes(properties, MapiKnownProperties.PidTag.NameidStreamString), allowEmptySet: true, (code, message, severity) =>
                diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_PST_NAMEID_" + code, message, severity, location))));

    private static byte[] GetBytes(IEnumerable<MapiProperty> properties, MapiPropertyKey<byte[]> key) {
        MapiProperty? property = properties.GetMapiProperty(key);
        return property?.Value as byte[] ?? property?.RawData ?? Array.Empty<byte>();
    }
}
