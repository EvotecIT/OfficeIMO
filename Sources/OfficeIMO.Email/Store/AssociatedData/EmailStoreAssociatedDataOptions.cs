namespace OfficeIMO.Email.Store;

/// <summary>Bounds and scope for reading folder-associated information (FAI).</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreAssociatedDataOptions {

    /// <summary>Optional folder scope; null includes the entire Store.</summary>
    public EmailStoreFolderId? FolderId { get; set; }

    /// <summary>Whether descendants of <see cref="FolderId"/> are included.</summary>
    public bool IncludeDescendants { get; set; }

    /// <summary>Maximum associated messages read.</summary>
    public int MaxItems { get; set; } = 10_000;

    /// <summary>Maximum decoded root-property bytes for any one associated message.</summary>
    public long MaxDecodedPropertyBytesPerItem { get; set; } = 16 * 1024 * 1024;

    /// <summary>Maximum bytes accepted for any XML configuration stream.</summary>
    public int MaxXmlBytes { get; set; } = 4 * 1024 * 1024;

    /// <summary>Whether corrupt individual associated messages are reported and skipped.</summary>
    public bool ContinueOnError { get; set; } = true;

    internal EmailStoreAssociatedDataOptions Validated() {
        if (FolderId.HasValue && FolderId.Value.IsEmpty) {
            throw new ArgumentException("The folder identifier cannot be empty.", nameof(FolderId));
        }
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDecodedPropertyBytesPerItem);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxXmlBytes);
        return this;
    }

}
