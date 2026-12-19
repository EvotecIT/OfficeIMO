namespace OfficeIMO.Email.Store;

/// <summary>Bounds for non-mutating recovery discovery through store indexes.</summary>
public sealed class EmailStoreRecoveryOptions {
    /// <summary>Optional folder identifier. Null scans every folder.</summary>
    public EmailStoreFolderId? FolderId { get; set; }

    /// <summary>Whether descendants of <see cref="FolderId"/> are included.</summary>
    public bool IncludeDescendants { get; set; }

    /// <summary>Whether associated-item indexes are scanned.</summary>
    public bool IncludeAssociatedItems { get; set; }

    /// <summary>Maximum item references examined.</summary>
    public int MaxItemsScanned { get; set; } = 1_000_000;

    /// <summary>Maximum recovered references retained in the report.</summary>
    public int MaxRecoveredItems { get; set; } = 10_000;

    internal EmailStoreRecoveryOptions Clone() =>
        new EmailStoreRecoveryOptions { FolderId = FolderId, IncludeDescendants = IncludeDescendants, IncludeAssociatedItems = IncludeAssociatedItems, MaxItemsScanned = MaxItemsScanned, MaxRecoveredItems = MaxRecoveredItems };

    internal EmailStoreRecoveryOptions Validated() {
        if (FolderId is { IsEmpty: true }) throw new ArgumentException("The folder identifier cannot be empty.", nameof(FolderId));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItemsScanned);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRecoveredItems);
        return this;
    }
}
