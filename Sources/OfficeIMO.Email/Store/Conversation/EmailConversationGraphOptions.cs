namespace OfficeIMO.Email.Store;

/// <summary>Scope, bounds, and heuristic policy for offline conversation graph construction.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailConversationGraphOptions {

    /// <summary>Optional typed folder scope. Null scans every folder.</summary>
    public EmailStoreFolderId? FolderId { get; set; }
    /// <summary>Whether descendants of the selected folder are included.</summary>
    public bool IncludeDescendants { get; set; } = true;
    /// <summary>Whether folder-associated information items are included.</summary>
    public bool IncludeAssociatedItems { get; set; }
    /// <summary>Whether indexed items missing from folder contents tables are included.</summary>
    public bool IncludeOrphanedItems { get; set; } = true;
    /// <summary>
    /// Whether otherwise unconnected items may be related by exact conversation topic or normalized subject.
    /// Such links are always marked heuristic.
    /// </summary>
    public bool IncludeSubjectHeuristics { get; set; } = true;
    /// <summary>Whether meeting Global Object IDs and task Global IDs form strong related-item links.</summary>
    public bool IncludeMeetingAndTaskLinks { get; set; } = true;
    /// <summary>Whether an unreadable item is diagnosed and retained as a summary-only graph node.</summary>
    public bool ContinueOnItemError { get; set; } = true;
    /// <summary>Maximum items scanned. The builder probes one additional reference to report truncation.</summary>
    public int MaxItems { get; set; } = 100000;
    /// <summary>Maximum distinct graph edges.</summary>
    public int MaxEdges { get; set; } = 500000;
    /// <summary>Maximum Message-ID values decoded from one References field.</summary>
    public int MaxReferencesPerItem { get; set; } = 256;
    /// <summary>Per-item decoded-property byte cap for selective metadata reads.</summary>
    public long MaxDecodedPropertyBytesPerItem { get; set; } = 4L * 1024L * 1024L;

    internal EmailConversationGraphOptions Validated() {
        if (FolderId.HasValue && FolderId.Value.IsEmpty) throw new ArgumentException(
            "A folder scope cannot be empty.", nameof(FolderId));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEdges);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxReferencesPerItem);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDecodedPropertyBytesPerItem);
        return this;
    }

}
