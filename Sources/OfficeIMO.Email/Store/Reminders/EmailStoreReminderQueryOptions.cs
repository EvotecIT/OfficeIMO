namespace OfficeIMO.Email.Store;

/// <summary>Bounds and domain behavior for building an Outlook-compatible reminder queue.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreReminderQueryOptions {

    /// <summary>Optional folder scope.</summary>
    public EmailStoreFolderId? FolderId { get; set; }
    /// <summary>Whether descendants of the selected folder are included.</summary>
    public bool IncludeDescendants { get; set; }
    /// <summary>Whether disabled reminders with reminder-property evidence are returned.</summary>
    public bool IncludeInactive { get; set; }
    /// <summary>Whether folders excluded from the Outlook reminder domain are scanned.</summary>
    public bool IncludeExcludedFolders { get; set; }
    /// <summary>Instant used to classify pending and overdue reminders. Null, the default, uses the time of the query.</summary>
    public DateTimeOffset? AsOf { get; set; }
    /// <summary>Maximum eligible normal item references examined after reminder-domain folder filtering.</summary>
    public int MaxItemsScanned { get; set; } = 1_000_000;
    /// <summary>Maximum reminder rows returned.</summary>
    public int MaxResults { get; set; } = 100_000;
    /// <summary>Maximum decoded root-property bytes per examined item.</summary>
    public long MaxDecodedPropertyBytesPerItem { get; set; } = 4 * 1024 * 1024;
    /// <summary>Whether corrupt individual items are diagnosed and skipped.</summary>
    public bool ContinueOnError { get; set; } = true;

    internal EmailStoreReminderQueryOptions Validated() {
        if (FolderId.HasValue && FolderId.Value.IsEmpty) throw new ArgumentException("The folder identifier cannot be empty.", nameof(FolderId));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItemsScanned);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxResults);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDecodedPropertyBytesPerItem);
        return this;
    }

}
