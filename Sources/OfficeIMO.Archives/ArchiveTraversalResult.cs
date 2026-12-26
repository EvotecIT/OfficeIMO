namespace OfficeIMO.Archives;

/// <summary>Members accepted by <see cref="ArchiveReader.Traverse"/>, with the reasons other members were skipped.</summary>
public sealed class ArchiveTraversalResult {
    internal ArchiveTraversalResult(IReadOnlyList<ArchiveEntry> entries, IReadOnlyList<ArchiveDiagnostic> diagnostics,
        long selectedBytes, int visitedEntryCount) {
        Entries = entries; Diagnostics = diagnostics; SelectedBytes = selectedBytes; VisitedEntryCount = visitedEntryCount;
    }

    /// <summary>Accepted members in visiting order.</summary>
    public IReadOnlyList<ArchiveEntry> Entries { get; }

    /// <summary>Skipped members and stop reasons, bounded by <see cref="ArchiveTraversalOptions.MaxDiagnostics"/>.</summary>
    public IReadOnlyList<ArchiveDiagnostic> Diagnostics { get; }

    /// <summary>Combined declared size of the accepted file members.</summary>
    public long SelectedBytes { get; }

    /// <summary>Number of members examined before traversal finished or stopped.</summary>
    public int VisitedEntryCount { get; }
}
