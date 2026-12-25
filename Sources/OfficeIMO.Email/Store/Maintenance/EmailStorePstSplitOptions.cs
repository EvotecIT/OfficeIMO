using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Query, size-estimation, verification, and commit policy for PST splitting.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStorePstSplitOptions {

    /// <summary>
    /// Items to write and their order over the parts. Null selects all normal, associated and orphaned items by received and
    /// sent time. MaxResults and ContinueOnError are ignored: a split takes every match and fails when one cannot be tested.
    /// </summary>
    public EmailStoreQuery? Query { get; set; }
    /// <summary>
    /// Estimated partition target. Final PST index/allocation overhead is reported after write and can differ.
    /// </summary>
    public long MaxEstimatedBytesPerPart { get; set; } = 3_500_000_000L;
    /// <summary>Estimate used when the source summary does not declare an item size.</summary>
    public long UnknownItemEstimateBytes { get; set; } = 1L * 1024L * 1024L;
    /// <summary>Additional planning allowance per item for PST rows, nodes, and indexes.</summary>
    public long PerItemOverheadBytes { get; set; } = 16L * 1024L;
    /// <summary>Maximum planned output parts.</summary>
    public int MaxParts { get; set; } = 1000;
    /// <summary>Whether an existing complete output set is transactionally replaced (<see cref="OfficeFileConflictPolicy.Replace"/>) or the call fails (<see cref="OfficeFileConflictPolicy.Fail"/>, the default).</summary>
    public OfficeFileConflictPolicy FileConflict { get; set; } = OfficeFileConflictPolicy.Fail;

    internal bool OverwriteExisting => FileConflict == OfficeFileConflictPolicy.Replace;
    /// <summary>What a fidelity warning or error does. <see cref="OfficeLossPolicy.Fail"/>, the default, leaves the destination untouched.</summary>
    public OfficeLossPolicy LossPolicy { get; set; } = OfficeLossPolicy.Fail;
    /// <summary>Whether an unreadable selected item is reported and skipped.</summary>
    public bool ContinueOnItemError { get; set; }
    /// <summary>Whether search folders are retained as static folders.</summary>
    public bool IncludeSearchFolders { get; set; }
    /// <summary>Maximum embedded-item depth read and written.</summary>
    public int MaxNestedMessageDepth { get; set; } = 32;
    /// <summary>Optional semantic verification policy.</summary>
    public EmailSemanticComparisonOptions? VerificationOptions { get; set; }
    /// <summary>Maximum mismatch/failure details retained per part.</summary>
    public int MaxVerificationIssues { get; set; } = 1000;

    internal EmailStorePstSplitOptions Validated() {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEstimatedBytesPerPart);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(UnknownItemEstimateBytes);
        ArgumentOutOfRangeException.ThrowIfNegative(PerItemOverheadBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxParts);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxVerificationIssues);
        if (Query?.ContinueFrom != null) throw new ArgumentException(
            "A split Query must start at the beginning; ContinueFrom is not accepted.", nameof(Query));
        if (FileConflict is not (OfficeFileConflictPolicy.Fail or OfficeFileConflictPolicy.Replace))
            throw new ArgumentOutOfRangeException(nameof(FileConflict), FileConflict, "Use Fail or Replace; this output keeps the names it was given.");
        return this;
    }

}
