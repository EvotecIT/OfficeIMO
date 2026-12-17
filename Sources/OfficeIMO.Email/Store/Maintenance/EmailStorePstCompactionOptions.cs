using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Selection, estimation, fidelity, and verification policy for a safe PST rewrite compaction.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStorePstCompactionOptions {
    private string? _displayName;

    /// <summary>Whether an existing distinct destination is atomically replaced after verification (<see cref="OfficeFileConflictPolicy.Replace"/>) or the call fails (<see cref="OfficeFileConflictPolicy.Fail"/>, the default).</summary>
    public OfficeFileConflictPolicy FileConflict { get; set; } = OfficeFileConflictPolicy.Fail;

    internal bool OverwriteExisting => FileConflict == OfficeFileConflictPolicy.Replace;
    /// <summary>What a fidelity warning or error does. <see cref="OfficeLossPolicy.Fail"/>, the default, leaves the destination untouched.</summary>
    public OfficeLossPolicy LossPolicy { get; set; } = OfficeLossPolicy.Fail;
    /// <summary>Whether an unreadable item is reported and skipped.</summary>
    public bool ContinueOnItemError { get; set; }
    /// <summary>Whether folder-associated information items are retained.</summary>
    public bool IncludeAssociatedItems { get; set; } = true;
    /// <summary>Whether readable source-index orphans are recovered into the compacted output.</summary>
    public bool IncludeOrphanedItems { get; set; } = true;
    /// <summary>Whether search folders are retained as static folders.</summary>
    public bool IncludeSearchFolders { get; set; }
    /// <summary>Maximum source references scanned and written.</summary>
    public int MaxItems { get; set; } = 1_000_000;
    /// <summary>Maximum embedded-item depth read and written.</summary>
    public int MaxNestedMessageDepth { get; set; } = 32;
    /// <summary>Planning estimate for items without a declared source size.</summary>
    public long UnknownItemEstimateBytes { get; set; } = 1L * 1024L * 1024L;
    /// <summary>Planning estimate for per-item PST rows, nodes, and indexes.</summary>
    public long PerItemOverheadBytes { get; set; } = 16L * 1024L;
    /// <summary>Planning estimate for fixed PST structures and allocation maps.</summary>
    public long FixedPstOverheadBytes { get; set; } = 1L * 1024L * 1024L;
    /// <summary>Optional destination display name.</summary>
    public string? DisplayName { get => _displayName; set => _displayName = string.IsNullOrWhiteSpace(value) ? null : value; }
    /// <summary>Optional semantic verification policy.</summary>
    public EmailSemanticComparisonOptions? VerificationOptions { get; set; }
    /// <summary>Maximum mismatch/failure details retained.</summary>
    public int MaxVerificationIssues { get; set; } = 1000;

    internal EmailStorePstCompactionOptions Validated() {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(UnknownItemEstimateBytes);
        ArgumentOutOfRangeException.ThrowIfNegative(PerItemOverheadBytes);
        ArgumentOutOfRangeException.ThrowIfNegative(FixedPstOverheadBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxVerificationIssues);
        if (FileConflict is not (OfficeFileConflictPolicy.Fail or OfficeFileConflictPolicy.Replace))
            throw new ArgumentOutOfRangeException(nameof(FileConflict), FileConflict, "Use Fail or Replace; this output keeps the names it was given.");
        return this;
    }
}
