namespace OfficeIMO.Email;

/// <summary>An attachment decoded from an MS-OXCFXICS message.</summary>
public sealed class FastTransferAttachment {
    internal FastTransferAttachment(List<MapiProperty> properties, FastTransferMessage? embeddedMessage) {
        Properties = properties.AsReadOnly();
        EmbeddedMessage = embeddedMessage;
    }

    /// <summary>MAPI properties of the attachment, including any by-value binary payload.</summary>
    public IReadOnlyList<MapiProperty> Properties { get; }

    /// <summary>Nested item for an embedded-message attachment.</summary>
    public FastTransferMessage? EmbeddedMessage { get; }
}
