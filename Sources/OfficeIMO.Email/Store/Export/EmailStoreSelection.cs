namespace OfficeIMO.Email.Store;

/// <summary>Which items of a store an export reads. Defaults to the normal items of every folder.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreSelection {
    /// <summary>Source folder identifier. Null selects every folder.</summary>
    public EmailStoreFolderId? FolderId { get; set; }

    /// <summary>Whether descendants of <see cref="FolderId"/> are included.</summary>
    public bool IncludeDescendants { get; set; }

    /// <summary>Whether folder-associated information items are included.</summary>
    public bool IncludeAssociatedItems { get; set; }

    /// <summary>Whether recoverable items absent from contents tables are included.</summary>
    public bool IncludeOrphanedItems { get; set; }

    /// <summary>Maximum items attempted. There is no limit by default; an export that stops at the limit reports that it was truncated.</summary>
    public int MaxItems { get; set; } = int.MaxValue;

    /// <summary>Creates an independent copy.</summary>
    public EmailStoreSelection Clone() => new EmailStoreSelection {
        FolderId = FolderId,
        IncludeDescendants = IncludeDescendants,
        IncludeAssociatedItems = IncludeAssociatedItems,
        IncludeOrphanedItems = IncludeOrphanedItems,
        MaxItems = MaxItems
    };

    internal void Validate() {
        if (FolderId is { IsEmpty: true }) throw new ArgumentException("The folder identifier cannot be empty.", nameof(FolderId));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems, nameof(MaxItems));
    }

    /// <summary>Enumerates one item past the limit, so an export can tell a complete selection from a truncated one.</summary>
    internal EmailStoreEnumerationOptions ToEnumeration(bool unlimited = false) => new EmailStoreEnumerationOptions {
        FolderId = FolderId,
        IncludeDescendants = IncludeDescendants,
        IncludeAssociatedItems = IncludeAssociatedItems,
        IncludeOrphanedItems = IncludeOrphanedItems,
        MaxItems = unlimited || MaxItems == int.MaxValue ? int.MaxValue : MaxItems + 1
    };
}
