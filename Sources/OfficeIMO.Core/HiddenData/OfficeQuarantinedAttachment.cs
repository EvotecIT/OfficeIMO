namespace OfficeIMO;

/// <summary>An attachment that hidden-data removal took out of a document and handed back because <see cref="OfficeHiddenDataOptions.QuarantineAttachments"/> was set.</summary>
public sealed class OfficeQuarantinedAttachment {
    private readonly byte[] _data;

    internal OfficeQuarantinedAttachment(string name, string? contentType, byte[] data) {
        Name = name;
        ContentType = contentType;
        _data = data;
    }

    /// <summary>The attachment's file name as the document recorded it.</summary>
    public string Name { get; }

    /// <summary>The media type the document declared for the attachment, or null when it declared none.</summary>
    public string? ContentType { get; }

    /// <summary>The length of the attachment in bytes.</summary>
    public long Length => _data.LongLength;

    /// <summary>Returns an owned copy of the attachment's decoded bytes.</summary>
    public byte[] ToBytes() => (byte[])_data.Clone();
}
