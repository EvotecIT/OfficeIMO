namespace OfficeIMO.Email;

/// <summary>Application level of a TNEF attribute.</summary>
public enum TnefAttributeLevel : byte {
    /// <summary>Message-level attribute.</summary>
    Message = 1,
    /// <summary>Attachment-level attribute.</summary>
    Attachment = 2
}

/// <summary>Raw, ordered TNEF attribute retained for diagnostics and regeneration.</summary>
public sealed class TnefAttribute {
    private readonly byte[] _data;
    private readonly int _offset;
    private readonly int _count;

    /// <summary>Creates an attribute.</summary>
    public TnefAttribute(TnefAttributeLevel level, uint tag, byte[] data, bool checksumIsValid = true)
        : this(level, tag, CopyOf(data), checksumIsValid) { }

    /// <summary>Keeps a payload in place. Nothing outside this library may be able to change its bytes.</summary>
    internal TnefAttribute(TnefAttributeLevel level, uint tag, ArraySegment<byte> ownedData, bool checksumIsValid) {
        Level = level;
        Tag = tag;
        _data = ownedData.Array!;
        _offset = ownedData.Offset;
        _count = ownedData.Count;
        ChecksumIsValid = checksumIsValid;
    }

    private static ArraySegment<byte> CopyOf(byte[] data) {
        ArgumentNullException.ThrowIfNull(data);
        return new ArraySegment<byte>((byte[])data.Clone());
    }

    /// <summary>Message or attachment level.</summary>
    public TnefAttributeLevel Level { get; }
    /// <summary>Combined TNEF attribute identifier and type.</summary>
    public uint Tag { get; }
    /// <summary>Attribute payload.</summary>
    public byte[] Data => EmailBinary.Slice(_data, _offset, _count);
    /// <summary>Whether the stored checksum matched the payload.</summary>
    public bool ChecksumIsValid { get; }
}
