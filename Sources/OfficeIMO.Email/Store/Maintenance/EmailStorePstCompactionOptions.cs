using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Selection, estimation, fidelity, and verification policy for a safe PST rewrite compaction.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStorePstCompactionOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStorePstCompactionOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        FileConflict = OfficeFileConflictPolicy.Fail;
        MaxOutputBytes = long.MaxValue;
    }

    private string? _displayName;

    /// <summary>Whether an unreadable item is reported and skipped. Off by default, unlike in exports, because the result is meant to replace the PST.</summary>
    public bool ContinueOnError { get; set; }
    /// <summary>Items kept in the compacted PST. The default also keeps associated items and recovers orphaned ones. Every folder and its normal items are always included.</summary>
    public EmailStoreScope Scope { get; set; } = new EmailStoreScope { IncludeAssociatedItems = true, IncludeOrphanedItems = true };
    /// <summary>Whether search folders are retained as static folders.</summary>
    public bool IncludeSearchFolders { get; set; }
    /// <summary>Maximum source references scanned and written.</summary>
    public int MaxItems { get; set; } = 1_000_000;
    /// <summary>Maximum embedded-item depth read and written.</summary>
    public int MaxNestedMessageDepth { get; set; } = 32;
    /// <summary>Optional destination display name.</summary>
    public string? DisplayName { get => _displayName; set => _displayName = string.IsNullOrWhiteSpace(value) ? null : value; }
    /// <summary>Optional semantic verification policy.</summary>
    public EmailSemanticComparisonOptions? VerificationOptions { get; set; }
    /// <summary>Maximum mismatch/failure details retained.</summary>
    public int MaxVerificationIssues { get; set; } = 1000;

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStorePstCompactionOptions Clone() => (EmailStorePstCompactionOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (EmailStorePstCompactionOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        copy.Scope = Scope?.Clone()!;
        copy.VerificationOptions = VerificationOptions?.Copy();
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("PST");
        OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
        EmailStoreScope.Require(Scope, "PST compaction", folder: false, withoutRegular: false);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems, nameof(MaxItems));
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth, nameof(MaxNestedMessageDepth));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxVerificationIssues, nameof(MaxVerificationIssues));
    }

    /// <summary>The validated copy one operation works with.</summary>
    internal static EmailStorePstCompactionOptions Snapshot(EmailStorePstCompactionOptions? options) {
        EmailStorePstCompactionOptions copy = options?.Clone() ?? new EmailStorePstCompactionOptions();
        copy.Validate();
        return copy;
    }
}
