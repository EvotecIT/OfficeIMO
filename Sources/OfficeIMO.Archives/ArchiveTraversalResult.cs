namespace OfficeIMO.Archives;

/// <summary>Members accepted by <see cref="ArchiveInspection.Traverse"/>, with the reasons other members were skipped.</summary>
public sealed class ArchiveTraversalResult {
    internal ArchiveTraversalResult(IReadOnlyList<ArchiveEntry> entries, IReadOnlyList<ArchiveTraversalWarning> warnings,
        long selectedBytes, int visitedEntryCount) {
        Entries = entries; Warnings = warnings; SelectedBytes = selectedBytes; VisitedEntryCount = visitedEntryCount;
    }

    /// <summary>Accepted members in visiting order.</summary>
    public IReadOnlyList<ArchiveEntry> Entries { get; }

    /// <summary>Skipped members and stop reasons, bounded by <see cref="ArchiveTraversalOptions.MaxWarnings"/>.</summary>
    public IReadOnlyList<ArchiveTraversalWarning> Warnings { get; }

    /// <summary>Combined declared size of the accepted file members.</summary>
    public long SelectedBytes { get; }

    /// <summary>Number of members examined before traversal finished or stopped.</summary>
    public int VisitedEntryCount { get; }
}
