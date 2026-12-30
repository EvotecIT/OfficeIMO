namespace OfficeIMO.Archives;

/// <summary>Selection policy for ingesting the members of an opened archive. Input limits, passwords and name decoding
/// belong to <see cref="ArchiveReaderOptions"/>; these settings only decide which inventoried members are accepted.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ArchiveTraversalOptions {
    /// <summary>Maximum accepted members. Traversal stops with a diagnostic when it is reached. Defaults to 200,000, the number
    /// of members a reader inventories; the size, depth and compression limits below bound a hostile archive.</summary>
    public int MaxSelectedEntryCount { get; set; } = 200_000;

    /// <summary>Maximum diagnostics kept. The last one then says that further ones were omitted.</summary>
    public int MaxDiagnostics { get; set; } = 256;

    /// <summary>Maximum path depth of an accepted member, counted in path segments.</summary>
    public int MaxPathDepth { get; set; } = 16;

    /// <summary>Maximum combined declared size of accepted members. Null removes the limit.</summary>
    public long? MaxExpandedBytes { get; set; } = 512L * 1024 * 1024;

    /// <summary>Maximum declared size of one accepted member. Null removes the limit.</summary>
    public long? MaxEntryBytes { get; set; } = 128L * 1024 * 1024;

    /// <summary>Maximum ratio of declared size to compressed size for an accepted member. Null removes the limit.</summary>
    public double? MaxCompressionRatio { get; set; } = 300;

    /// <summary>Whether directory members are returned.</summary>
    public bool IncludeDirectories { get; set; }

    /// <summary>Whether members are visited in ordinal path order instead of source order.</summary>
    public bool DeterministicOrder { get; set; } = true;

    /// <summary>Optional filter on the normalized member path. Members it rejects are skipped without a diagnostic.</summary>
    public Func<string, bool>? IncludeFile { get; set; }
}
