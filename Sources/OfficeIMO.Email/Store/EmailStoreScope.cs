namespace OfficeIMO.Email.Store;

/// <summary>The items of a store that an operation reads. Defaults to the normal items of every folder.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreScope {
    /// <summary>Folder to read. Null reads every folder.</summary>
    public EmailStoreFolderId? FolderId { get; set; }

    /// <summary>Whether the folders below <see cref="FolderId"/> are included.</summary>
    public bool IncludeDescendants { get; set; }

    /// <summary>Whether normal folder contents are included.</summary>
    public bool IncludeRegularItems { get; set; } = true;

    /// <summary>Whether hidden items such as folder views and rules (folder-associated information) are included.</summary>
    public bool IncludeAssociatedItems { get; set; }

    /// <summary>Whether items that no folder lists, but the source still holds, are included.</summary>
    public bool IncludeOrphanedItems { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public EmailStoreScope Clone() => (EmailStoreScope)MemberwiseClone();

    internal EmailStoreEnumerationOptions ToEnumeration(int maxItems = int.MaxValue) => new EmailStoreEnumerationOptions {
        FolderId = FolderId,
        IncludeDescendants = IncludeDescendants,
        IncludeRegularItems = IncludeRegularItems,
        IncludeAssociatedItems = IncludeAssociatedItems,
        IncludeOrphanedItems = IncludeOrphanedItems,
        MaxItems = maxItems
    };
}
