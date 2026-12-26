namespace OfficeIMO.Email.Store;

/// <summary>Bounds and domain behavior for building an Outlook-compatible reminder queue.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreReminderQueryOptions {

    /// <summary>Folders to read. Reminders are on normal items, so associated and orphaned items must stay off.</summary>
    public EmailStoreScope Scope { get; set; } = new EmailStoreScope();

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
    public long MaxDecodedPropertyBytes { get; set; } = 4 * 1024 * 1024;
    /// <summary>Whether corrupt individual items are diagnosed and skipped.</summary>
    public bool ContinueOnError { get; set; } = true;

    internal EmailStoreReminderQueryOptions Validated() {
        EmailStoreScope.Require(Scope, "The reminder queue", associated: false, orphaned: false, withoutRegular: false);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItemsScanned);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxResults);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDecodedPropertyBytes);
        return this;
    }

}
