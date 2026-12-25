using OfficeIMO.Email;
using System.Security.Cryptography;

namespace OfficeIMO.Email.Store;

/// <summary>Controls bounded, dependency-free merging of multiple stores into one Unicode PST.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStorePstMergeOptions {
    private const string DefaultDisplayName = "OfficeIMO Merged Stores";
    private string _displayName = DefaultDisplayName;

    /// <summary>Whether an existing destination is atomically replaced (<see cref="OfficeFileConflictPolicy.Replace"/>) or the call fails (<see cref="OfficeFileConflictPolicy.Fail"/>, the default).</summary>
    public OfficeFileConflictPolicy FileConflict { get; set; } = OfficeFileConflictPolicy.Fail;

    internal bool OverwriteExisting => FileConflict == OfficeFileConflictPolicy.Replace;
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
    public bool ContinueOnItemError { get; set; } = true;
    /// <summary>Whether folder-associated information items are included.</summary>
    public bool IncludeAssociatedItems { get; set; } = true;
    /// <summary>Whether orphaned PST/OST items recovered from source indexes are included.</summary>
    public bool IncludeOrphanedItems { get; set; } = true;
    /// <summary>Whether search-folder results are copied as static folders and items.</summary>
    public bool IncludeSearchFolders { get; set; }
    /// <summary>Maximum source items inspected across the complete merge.</summary>
    public int MaxItems { get; set; } = int.MaxValue;
    /// <summary>Maximum destination folders.</summary>
    public int MaxFolderCount { get; set; } = 100_000;
    /// <summary>Maximum embedded-message nesting depth written.</summary>
    public int MaxNestedMessageDepth { get; set; } = 32;
    /// <summary>Maximum retries after transient source I/O failures, including deferred attachment reads for fingerprints.</summary>
    public int MaxRetries { get; set; } = 2;
    /// <summary>Delay between transient I/O attempts.</summary>
    public TimeSpan RetryDelay { get; set; } = TimeSpan.FromMilliseconds(100);
    /// <summary>Maximum PST index records sorted in managed memory at once.</summary>
    public int MaxIndexRecordsInMemory { get; set; } = 65_536;
    /// <summary>Maximum detailed diagnostics retained in the report.</summary>
    public int MaxDiagnostics { get; set; } = 10_000;
    /// <summary>Optional privacy-safe progress sink.</summary>
    public IProgress<EmailStoreMergeProgress>? Progress { get; set; }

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

    internal EmailStorePstMergeOptions Validated() {
        if (!Enum.IsDefined(typeof(EmailStoreMergeFolderMode), FolderMode)) {
            throw new ArgumentOutOfRangeException(nameof(FolderMode));
        }
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxFolderCount);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxRetries);
        if (RetryDelay < TimeSpan.Zero || RetryDelay > TimeSpan.FromMinutes(1)) {
            throw new ArgumentOutOfRangeException(nameof(RetryDelay));
        }
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxIndexRecordsInMemory);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDiagnostics);
        if (FileConflict is not (OfficeFileConflictPolicy.Fail or OfficeFileConflictPolicy.Replace))
            throw new ArgumentOutOfRangeException(nameof(FileConflict), FileConflict, "Use Fail or Replace; this output keeps the names it was given.");
        return this;
    }

}
