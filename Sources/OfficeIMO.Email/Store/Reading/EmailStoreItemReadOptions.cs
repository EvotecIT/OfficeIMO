namespace OfficeIMO.Email.Store;

/// <summary>Controls which parts are decoded when one selected store item is read.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreItemReadOptions {
    private EmailStoreItemReadParts _parts = EmailStoreItemReadParts.All;

    internal static EmailStoreItemReadOptions Defaults { get; } = new EmailStoreItemReadOptions();

    /// <summary>All parts, and the stored bytes of the message for a copy, so an export reads its source once.</summary>
    internal static EmailStoreItemReadOptions WithOriginal { get; } = new EmailStoreItemReadOptions { KeepsOriginal = true };

    /// <summary>Whether <see cref="EmailStoreItem.OriginalMessage"/> is filled when the backend has read the bytes anyway.</summary>
    internal bool KeepsOriginal { get; init; }

    /// <summary>Parts requested from the store backend. Dependent parts are included automatically. Defaults to all parts.</summary>
    public EmailStoreItemReadParts Parts {
        get => _parts;
        set {
            if ((value & ~EmailStoreItemReadParts.All) != 0) throw new ArgumentOutOfRangeException(nameof(value));
            _parts = Normalize(value);
        }
    }

    /// <summary>
    /// Optional per-read cap for decoded property bytes. Backends may narrow this further and never widen
    /// <see cref="EmailStoreReaderOptions.MaxDecodedPropertyBytes"/>.
    /// </summary>
    public long? MaxDecodedPropertyBytes { get; set; }

    /// <summary>
    /// Whether a capable session should expose attachment payloads through reopenable streams even when the
    /// store's compatibility options normally retain byte arrays.
    /// </summary>
    public bool PreferStreamingAttachmentContent { get; set; }

    // Name reported when MaxDecodedPropertyBytes stops a read. An operation that fills it from its own option names that option.
    internal string DecodedPropertyLimitName { get; init; } = nameof(MaxDecodedPropertyBytes);

    /// <summary>Returns true when a part is requested.</summary>
    public bool Includes(EmailStoreItemReadParts part) => (Parts & part) == part;

    private static EmailStoreItemReadParts Normalize(EmailStoreItemReadParts parts) {
        if ((parts & EmailStoreItemReadParts.AttachmentContent) != 0) {
            parts |= EmailStoreItemReadParts.AttachmentMetadata;
        }
        if ((parts & EmailStoreItemReadParts.EmbeddedItems) != 0) {
            parts |= EmailStoreItemReadParts.AttachmentMetadata;
        }
        if (parts != EmailStoreItemReadParts.None) parts |= EmailStoreItemReadParts.Metadata;
        return parts;
    }

    internal EmailStoreItemReadOptions Validated() {
        if (MaxDecodedPropertyBytes.HasValue && MaxDecodedPropertyBytes.Value <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxDecodedPropertyBytes));
        }
        return this;
    }

}
