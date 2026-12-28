namespace OfficeIMO.Email;

/// <summary>Typed MAPI property retained from or intended for an MSG/TNEF artifact.</summary>
public sealed class MapiProperty {
    // Either the value itself, or a SharedBytes.Member that makes it when it is asked for.
    private object? _value;
    private object? _rawData;

    /// <summary>Creates a property.</summary>
    public MapiProperty(ushort propertyId, MapiPropertyType propertyType, object? value = null,
        uint flags = 0x00000006, MapiNamedProperty? name = null) {
        PropertyId = propertyId;
        PropertyType = propertyType;
        Value = value;
        Flags = flags;
        Name = name;
    }

    /// <summary>Property ID encoded in the high 16 bits of a property tag.</summary>
    public ushort PropertyId { get; set; }

    /// <summary>Property value type.</summary>
    public MapiPropertyType PropertyType { get; set; }

    /// <summary>Combined property tag.</summary>
    public uint PropertyTag => ((uint)PropertyId << 16) | (ushort)PropertyType;

    /// <summary>Property stream flags.</summary>
    public uint Flags { get; set; }

    /// <summary>Decoded scalar or array value.</summary>
    public object? Value {
        get => _value is SharedBytes.Member shared ? shared.Array : _value;
        set => _value = value;
    }

    /// <summary>
    /// Original serialized value bytes when available. String8 properties retain these bytes when written so an
    /// untouched value is not damaged by a decode/re-encode cycle; clear this property when replacing the value.
    /// </summary>
    public byte[]? RawData {
        get => _rawData is SharedBytes.Member shared ? shared.Array : (byte[]?)_rawData;
        set => _rawData = value;
    }

    /// <summary>Lets the value and the raw data come from the same bytes.</summary>
    internal void SetSharedValue(SharedBytes.Member value, SharedBytes.Member rawData) {
        _value = value;
        _rawData = rawData;
    }

    /// <summary>Another member with the bytes of the value, or null when the value has them alone.</summary>
    internal SharedBytes.Member? ShareValue() => (_value as SharedBytes.Member)?.ShareAgain();

    /// <summary>The binary value, which the caller of this method only looks at.</summary>
    internal byte[]? PeekBinaryValue() => _value is SharedBytes.Member shared ? shared.Peek() : _value as byte[];

    /// <summary>Canonical named-property identity for mapped IDs.</summary>
    public MapiNamedProperty? Name { get; set; }
}
