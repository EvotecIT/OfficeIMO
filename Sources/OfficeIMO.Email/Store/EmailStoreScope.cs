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

    /// <summary>Rejects a scope that is missing, empty, or asks for something the operation does not support.</summary>
    internal static void Require(EmailStoreScope? scope, string operation, bool folder = true, bool associated = true,
        bool orphaned = true, bool withoutRegular = true) {
        ArgumentNullException.ThrowIfNull(scope, "Scope");
        if (scope!.FolderId is { IsEmpty: true }) throw new ArgumentException("The folder identifier cannot be empty.", nameof(FolderId));
        if (!folder && scope.FolderId.HasValue) throw Unsupported(operation, "always covers the whole store, so FolderId must stay null");
        if (!associated && scope.IncludeAssociatedItems) throw Unsupported(operation, "reads no associated items, so IncludeAssociatedItems must stay false");
        if (!orphaned && scope.IncludeOrphanedItems) throw Unsupported(operation, "reads no orphaned items, so IncludeOrphanedItems must stay false");
        if (!withoutRegular && !scope.IncludeRegularItems) throw Unsupported(operation, "always includes normal items, so IncludeRegularItems must stay true");
        if (!scope.IncludeRegularItems && !scope.IncludeAssociatedItems)
            throw new ArgumentException("The scope includes neither normal nor associated items.", "Scope");
    }

    internal static ArgumentException Unsupported(string operation, string reason) =>
        new ArgumentException(string.Concat(operation, " ", reason, "."), "Scope");

    internal EmailStoreEnumerationOptions ToEnumeration(int maxItems = int.MaxValue) => new EmailStoreEnumerationOptions {
        FolderId = FolderId,
        IncludeDescendants = IncludeDescendants,
        IncludeRegularItems = IncludeRegularItems,
        IncludeAssociatedItems = IncludeAssociatedItems,
        IncludeOrphanedItems = IncludeOrphanedItems,
        MaxItems = maxItems
    };
}
