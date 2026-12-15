using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Query, size-estimation, verification, and commit policy for PST splitting.</summary>
public sealed class EmailStorePstSplitOptions {
    /// <summary>Creates split options.</summary>
    public EmailStorePstSplitOptions(
        EmailStoreTableQuery? query = null,
        long maxEstimatedBytesPerPart = 3_500_000_000L,
        long unknownItemEstimateBytes = 1L * 1024L * 1024L,
        long perItemOverheadBytes = 16L * 1024L,
        int maxParts = 1000,
        OfficeFileConflictPolicy fileConflict = OfficeFileConflictPolicy.Fail,
        OfficeLossPolicy lossPolicy = OfficeLossPolicy.Fail,
        bool continueOnItemError = false,
        bool includeSearchFolders = false,
        int maxNestedMessageDepth = 32,
        EmailSemanticComparisonOptions? verificationOptions = null,
        int maxVerificationIssues = 1000) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxEstimatedBytesPerPart);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(unknownItemEstimateBytes);
        ArgumentOutOfRangeException.ThrowIfNegative(perItemOverheadBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxParts);
        ArgumentOutOfRangeException.ThrowIfNegative(maxNestedMessageDepth);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxVerificationIssues);
        if (query?.ContinuationToken != null) throw new ArgumentException(
            "A split query must start at the beginning; continuation tokens are not accepted.", nameof(query));
        Query = query;
        MaxEstimatedBytesPerPart = maxEstimatedBytesPerPart;
        UnknownItemEstimateBytes = unknownItemEstimateBytes;
        PerItemOverheadBytes = perItemOverheadBytes;
        MaxParts = maxParts;
        if (fileConflict is not (OfficeFileConflictPolicy.Fail or OfficeFileConflictPolicy.Replace))
            throw new ArgumentOutOfRangeException(nameof(fileConflict), fileConflict, "Use Fail or Replace; this output keeps the names it was given.");
        FileConflict = fileConflict;
        LossPolicy = lossPolicy;
        ContinueOnItemError = continueOnItemError;
        IncludeSearchFolders = includeSearchFolders;
        MaxNestedMessageDepth = maxNestedMessageDepth;
        VerificationOptions = verificationOptions;
        MaxVerificationIssues = maxVerificationIssues;
    }

    /// <summary>
    /// Optional typed table query. Null selects all normal, associated, and source-index orphan items.
    /// Query sorting defines deterministic part order.
    /// </summary>
    public EmailStoreTableQuery? Query { get; }
    /// <summary>
    /// Estimated partition target. Final PST index/allocation overhead is reported after write and can differ.
    /// </summary>
    public long MaxEstimatedBytesPerPart { get; }
    /// <summary>Estimate used when the source summary does not declare an item size.</summary>
    public long UnknownItemEstimateBytes { get; }
    /// <summary>Additional planning allowance per item for PST rows, nodes, and indexes.</summary>
    public long PerItemOverheadBytes { get; }
    /// <summary>Maximum planned output parts.</summary>
    public int MaxParts { get; }
    /// <summary>Whether an existing complete output set is transactionally replaced (<see cref="OfficeFileConflictPolicy.Replace"/>) or the call fails (<see cref="OfficeFileConflictPolicy.Fail"/>, the default).</summary>
    public OfficeFileConflictPolicy FileConflict { get; }

    internal bool OverwriteExisting => FileConflict == OfficeFileConflictPolicy.Replace;
    /// <summary>What a fidelity warning or error does. <see cref="OfficeLossPolicy.Fail"/>, the default, leaves the destination untouched.</summary>
    public OfficeLossPolicy LossPolicy { get; }
    /// <summary>Whether an unreadable selected item is reported and skipped.</summary>
    public bool ContinueOnItemError { get; }
    /// <summary>Whether search folders are retained as static folders.</summary>
    public bool IncludeSearchFolders { get; }
    /// <summary>Maximum embedded-item depth read and written.</summary>
    public int MaxNestedMessageDepth { get; }
    /// <summary>Optional semantic verification policy.</summary>
    public EmailSemanticComparisonOptions? VerificationOptions { get; }
    /// <summary>Maximum mismatch/failure details retained per part.</summary>
    public int MaxVerificationIssues { get; }
}
