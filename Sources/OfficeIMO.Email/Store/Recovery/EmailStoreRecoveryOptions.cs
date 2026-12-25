namespace OfficeIMO.Email.Store;

/// <summary>Bounds for non-mutating recovery discovery through store indexes.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreRecoveryOptions {
    /// <summary>Where to look for orphaned items. The normal items are read to tell which ones no folder lists. Set <see cref="EmailStoreScope.IncludeAssociatedItems"/> to look through associated items as well.</summary>
    public EmailStoreScope Scope { get; set; } = new EmailStoreScope { IncludeOrphanedItems = true };

    /// <summary>Maximum item references examined.</summary>
    public int MaxItemsScanned { get; set; } = 1_000_000;

    /// <summary>Maximum recovered references retained in the report.</summary>
    public int MaxRecoveredItems { get; set; } = 10_000;

    /// <summary>Creates an independent copy.</summary>
    public EmailStoreRecoveryOptions Clone() {
        var copy = (EmailStoreRecoveryOptions)MemberwiseClone();
        copy.Scope = Scope?.Clone()!;
        return copy;
    }

    internal EmailStoreRecoveryOptions Validated() {
        EmailStoreScope.Require(Scope, "Recovery", withoutRegular: false);
        if (!Scope.IncludeOrphanedItems) throw EmailStoreScope.Unsupported("Recovery", "looks for orphaned items, so IncludeOrphanedItems must stay true");
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItemsScanned);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRecoveredItems);
        return this;
    }
}
