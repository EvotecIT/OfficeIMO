namespace OfficeIMO.Archives;

/// <summary>Progress of an archive operation, reported through the <c>Progress</c> property of its options after each
/// entry and, for long streams, after each block of bytes.</summary>
public sealed class ArchiveProgress {
    internal ArchiveProgress(string? entryPath, int entriesProcessed, int? entryCount, long bytesProcessed, long? totalBytes) {
        EntryPath = entryPath;
        EntriesProcessed = entriesProcessed;
        EntryCount = entryCount;
        BytesProcessed = bytesProcessed;
        TotalBytes = totalBytes;
    }

    /// <summary>The entry being processed, or null for a single compressed stream.</summary>
    public string? EntryPath { get; }
    /// <summary>Entries completed so far.</summary>
    public int EntriesProcessed { get; }
    /// <summary>Entries in the whole operation, when known.</summary>
    public int? EntryCount { get; }
    /// <summary>Uncompressed bytes processed so far.</summary>
    public long BytesProcessed { get; }
    /// <summary>Uncompressed bytes in the whole operation, when known.</summary>
    public long? TotalBytes { get; }
}
