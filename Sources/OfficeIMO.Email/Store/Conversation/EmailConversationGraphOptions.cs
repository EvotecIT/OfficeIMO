namespace OfficeIMO.Email.Store;

/// <summary>Scope, bounds, and heuristic policy for offline conversation graph construction.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailConversationGraphOptions {

    /// <summary>Items to connect. The default covers every folder and orphaned items, and the folders below a chosen folder.</summary>
    public EmailStoreScope Scope { get; set; } = new EmailStoreScope { IncludeDescendants = true, IncludeOrphanedItems = true };

    /// <summary>
    /// Whether otherwise unconnected items may be related by exact conversation topic or normalized subject.
    /// Such links are always marked heuristic.
    /// </summary>
    public bool IncludeSubjectHeuristics { get; set; } = true;
    /// <summary>Whether meeting Global Object IDs and task Global IDs form strong related-item links.</summary>
    public bool IncludeMeetingAndTaskLinks { get; set; } = true;
    /// <summary>Whether an unreadable item is diagnosed and retained as a summary-only graph node.</summary>
    public bool ContinueOnError { get; set; } = true;
    /// <summary>Maximum items scanned. The builder probes one additional reference to report truncation.</summary>
    public int MaxItems { get; set; } = 100000;
    /// <summary>Maximum distinct graph edges.</summary>
    public int MaxEdges { get; set; } = 500000;
    /// <summary>Maximum Message-ID values decoded from one References field.</summary>
    public int MaxReferencesPerItem { get; set; } = 256;
    /// <summary>Per-item decoded-property byte cap for selective metadata reads.</summary>
    public long MaxDecodedPropertyBytes { get; set; } = 4L * 1024L * 1024L;

    internal EmailConversationGraphOptions Validated() {
        EmailStoreScope.Require(Scope, "A conversation graph");
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEdges);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxReferencesPerItem);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDecodedPropertyBytes);
        return this;
    }

}
