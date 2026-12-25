using OfficeIMO.Core.Internal;
using OfficeIMO.Email;
using System.Security.Cryptography;

namespace OfficeIMO.Email.Store;

/// <summary>Controls bounded, dependency-free merging of multiple stores into one Unicode PST.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStorePstMergeOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStorePstMergeOptions() {
        FileConflict = OfficeFileConflictPolicy.Fail;
        MaxOutputBytes = long.MaxValue;
    }

    private const string DefaultDisplayName = "OfficeIMO Merged Stores";
    private string _displayName = DefaultDisplayName;

    /// <summary>Destination message-store display name.</summary>
    public string DisplayName { get => _displayName; set => _displayName = string.IsNullOrWhiteSpace(value) ? DefaultDisplayName : value.Trim(); }
    /// <summary>Folder mapping policy.</summary>
    public EmailStoreMergeFolderMode FolderMode { get; set; } = EmailStoreMergeFolderMode.SeparateSourceRoots;
    /// <summary>Whether semantically equivalent items are written once.</summary>
    public bool Deduplicate { get; set; } = true;
    /// <summary>
    /// Semantic policy used by the disk-backed deduplication index. Null, the default, uses a deduplication profile keyed with a
    /// random secret created for each merge.
    /// </summary>
    public EmailSemanticComparisonOptions? DeduplicationOptions { get; set; }
    /// <summary>
    /// Whether an unreadable source is diagnosed and the remaining sources continue. An mbox, OLM or DBX source that changes while
    /// its items are merged always stops the merge, and no PST is published.
    /// </summary>
    public bool ContinueOnSourceError { get; set; } = true;
    /// <summary>Whether a permanently unreadable item is diagnosed and skipped.</summary>
    public bool ContinueOnError { get; set; } = true;
    /// <summary>Items read from each source. The default also reads associated items and recovers orphaned ones. Every folder and its normal items are always included.</summary>
    public EmailStoreScope Scope { get; set; } = new EmailStoreScope { IncludeAssociatedItems = true, IncludeOrphanedItems = true };
    /// <summary>Whether search-folder results are copied as static folders and items.</summary>
    public bool IncludeSearchFolders { get; set; }
    /// <summary>Maximum source items inspected across the complete merge.</summary>
    public int MaxItems { get; set; } = int.MaxValue;
    /// <summary>Maximum destination folders.</summary>
    public int MaxFolders { get; set; } = 100_000;
    /// <summary>Maximum embedded-message nesting depth written.</summary>
    public int MaxNestedMessageDepth { get; set; } = 32;
    /// <summary>Maximum retries after transient source I/O failures, including deferred attachment reads for fingerprints.</summary>
    public int MaxRetries { get; set; } = 2;
    /// <summary>Delay between transient I/O attempts.</summary>
    public TimeSpan RetryDelay { get; set; } = TimeSpan.FromMilliseconds(100);
    /// <summary>Maximum PST index records sorted in managed memory at once.</summary>
    internal int MaxIndexRecordsInMemory { get; set; } = 65_536;
    /// <summary>Maximum detailed diagnostics retained in the report.</summary>
    public int MaxDiagnostics { get; set; } = 10_000;
    internal EmailSemanticComparisonOptions ResolveDeduplicationOptions() =>
        (DeduplicationOptions ?? CreatePrivateDeduplicationOptions()).Validated();

    private static EmailSemanticComparisonOptions CreatePrivateDeduplicationOptions() {
        var key = new byte[32];
        using (RandomNumberGenerator random = RandomNumberGenerator.Create()) random.GetBytes(key);
        try {
            return new EmailSemanticComparisonOptions {
                Profile = EmailSemanticComparisonProfile.Deduplication, DigestKey = key
            };
        } finally {
            Array.Clear(key, 0, key.Length);
        }
    }

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStorePstMergeOptions Clone() => (EmailStorePstMergeOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (EmailStorePstMergeOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        copy.Scope = Scope?.Clone()!;
        copy.DeduplicationOptions = DeduplicationOptions?.Copy();
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("PST");
        OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
        if (!Enum.IsDefined(typeof(EmailStoreMergeFolderMode), FolderMode)) throw new ArgumentOutOfRangeException(nameof(FolderMode));
        EmailStoreScope.Require(Scope, "PST merge", folder: false, withoutRegular: false);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems, nameof(MaxItems));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxFolders, nameof(MaxFolders));
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth, nameof(MaxNestedMessageDepth));
        ArgumentOutOfRangeException.ThrowIfNegative(MaxRetries, nameof(MaxRetries));
        if (RetryDelay < TimeSpan.Zero || RetryDelay > TimeSpan.FromMinutes(1)) throw new ArgumentOutOfRangeException(nameof(RetryDelay));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxIndexRecordsInMemory, nameof(MaxIndexRecordsInMemory));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDiagnostics, nameof(MaxDiagnostics));
    }

    /// <summary>The validated copy one operation works with.</summary>
    internal static EmailStorePstMergeOptions Snapshot(EmailStorePstMergeOptions? options) {
        EmailStorePstMergeOptions copy = options?.Clone() ?? new EmailStorePstMergeOptions();
        copy.Validate();
        return copy;
    }
}
