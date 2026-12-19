namespace OfficeIMO.Email.Store;

/// <summary>Controls bounded lightweight item enumeration from an open store.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreEnumerationOptions {
    /// <summary>Optional folder identifier. Null enumerates every folder.</summary>
    public EmailStoreFolderId? FolderId { get; set; }

    /// <summary>Whether descendants of <see cref="FolderId"/> are included.</summary>
    public bool IncludeDescendants { get; set; }

    /// <summary>Whether folder-associated information items are included.</summary>
    public bool IncludeAssociatedItems { get; set; }

    /// <summary>Whether items missing from folder contents tables are recovered from source indexes.</summary>
    public bool IncludeOrphanedItems { get; set; }

    /// <summary>Maximum references returned by one enumeration.</summary>
    public int MaxItems { get; set; } = int.MaxValue;

    /// <summary>Whether normal folder contents are included.</summary>
    public bool IncludeRegularItems { get; set; } = true;

    /// <summary>Creates options for one typed folder scope.</summary>
    public static EmailStoreEnumerationOptions ForFolder(EmailStoreFolderId folderId,
        bool includeDescendants = false, bool includeAssociatedItems = false,
        int maxItems = int.MaxValue) =>
        new EmailStoreEnumerationOptions {
            FolderId = folderId, IncludeDescendants = includeDescendants,
            IncludeAssociatedItems = includeAssociatedItems, MaxItems = maxItems
        };

    /// <summary>Creates an associated-information-only scope without scanning normal item tables.</summary>
    public static EmailStoreEnumerationOptions ForAssociated(
        EmailStoreFolderId? folderId = null, bool includeDescendants = false,
        int maxItems = int.MaxValue) =>
        new EmailStoreEnumerationOptions {
            FolderId = folderId,
            IncludeDescendants = includeDescendants,
            IncludeAssociatedItems = true,
            IncludeOrphanedItems = false,
            MaxItems = maxItems,
            IncludeRegularItems = false
        };

    internal EmailStoreEnumerationOptions Validated() {
        if (FolderId is { IsEmpty: true }) throw new ArgumentException("The folder identifier cannot be empty.", nameof(FolderId));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems);
        if (!IncludeRegularItems && !IncludeAssociatedItems) {
            throw new ArgumentException("At least one regular or associated item scope must be included.");
        }
        return this;
    }
}
