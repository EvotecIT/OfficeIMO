using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Query, size-estimation, verification, and commit policy for PST splitting.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStorePstSplitOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStorePstSplitOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        FileConflict = OfficeFileConflictPolicy.Fail;
        MaxOutputBytes = long.MaxValue;
    }

    /// <summary>
    /// Items to write and their order over the parts. Null selects all normal, associated and orphaned items by received and
    /// sent time. MaxResults and ContinueOnError are ignored: a split takes every match and fails when one cannot be tested.
    /// </summary>
    public EmailStoreQuery? Query { get; set; }
    /// <summary>
    /// Estimated partition target. Final PST index/allocation overhead is reported after write and can differ.
    /// </summary>
    public long MaxEstimatedBytesPerPart { get; set; } = 3_500_000_000L;
    /// <summary>Maximum planned output parts.</summary>
    public int MaxParts { get; set; } = 1000;
    /// <summary>Whether an unreadable selected item is reported and skipped. Off by default, unlike in exports, because the parts are meant to replace the PST.</summary>
    public bool ContinueOnError { get; set; }
    /// <summary>Whether search folders are retained as static folders.</summary>
    public bool IncludeSearchFolders { get; set; }
    /// <summary>Maximum embedded-item depth read and written.</summary>
    public int MaxNestedMessageDepth { get; set; } = 32;
    /// <summary>Optional semantic verification policy.</summary>
    public EmailSemanticComparisonOptions? VerificationOptions { get; set; }
    /// <summary>Maximum mismatch/failure details retained per part.</summary>
    public int MaxVerificationIssues { get; set; } = 1000;

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStorePstSplitOptions Clone() => (EmailStorePstSplitOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (EmailStorePstSplitOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        copy.Query = Query?.Clone();
        copy.VerificationOptions = VerificationOptions?.Copy();
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("PST");
        OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEstimatedBytesPerPart, nameof(MaxEstimatedBytesPerPart));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxParts, nameof(MaxParts));
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth, nameof(MaxNestedMessageDepth));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxVerificationIssues, nameof(MaxVerificationIssues));
        if (Query?.ContinueFrom != null) throw new ArgumentException(
            "A split Query must start at the beginning; ContinueFrom is not accepted.", nameof(Query));
    }

    /// <summary>The validated copy one operation works with.</summary>
    internal static EmailStorePstSplitOptions Snapshot(EmailStorePstSplitOptions? options) {
        EmailStorePstSplitOptions copy = options?.Clone() ?? new EmailStorePstSplitOptions();
        copy.Validate();
        return copy;
    }
}
