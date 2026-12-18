namespace OfficeIMO.AI;

/// <summary>Hard bounds for a document operation. All batches share the request and duration budgets. The engine copies them when an operation starts.</summary>
[PowerForge.Fluent.Fluent]
public sealed record OfficeAILimits {
    /// <summary>Maximum source bytes copied from a file or caller stream.</summary>
    public long MaxInputBytes { get; set; } = 32 * 1024 * 1024;
    /// <summary>Maximum extracted text retained in a snapshot.</summary>
    public int MaxDocumentCharacters { get; set; } = 2_000_000;
    /// <summary>Maximum aggregate source-location and evidence identity characters retained in a snapshot.</summary>
    public int MaxEvidenceMetadataCharacters { get; set; } = 2_000_000;
    /// <summary>Maximum evidence records retained in a snapshot.</summary>
    public int MaxDocumentBlocks { get; set; } = 50_000;
    /// <summary>Maximum number of distinct source pages in a snapshot, independent of their original one-based numbers.</summary>
    public int MaxPages { get; set; } = 500;
    /// <summary>Maximum image count in a snapshot, independent of how many images belong to each page.</summary>
    public int MaxDocumentImages { get; set; } = 500;
    /// <summary>Maximum serialized evidence and user instructions per model request.</summary>
    public int MaxRequestCharacters { get; set; } = 48_000;
    /// <summary>Maximum model response characters per batch.</summary>
    public int MaxResponseCharacters { get; set; } = 64_000;
    /// <summary>Maximum model requests in the whole operation; no automatic repair requests are made.</summary>
    public int MaxRequests { get; set; } = 32;
    /// <summary>Calls reserved for combining Ask, Explain and Summarize drafts; zero disables reservation.</summary>
    /// <remarks>The effective reserve leaves at least two evidence calls when possible. One- and two-call budgets
    /// retain their evidence capacity. Extraction and parsing use the full request budget. Reservation does not
    /// guarantee that every synthesis group fits; incomplete output retains its source-linked drafts.</remarks>
    public int ReservedSynthesisRequests { get; set; } = 1;
    /// <summary>Maximum hierarchical combination passes for Ask, Explain and Summarize, sharing the operation request budget.</summary>
    public int MaxSynthesisPasses { get; set; } = 3;
    /// <summary>Maximum records of each result kind per batch.</summary>
    public int MaxResultItems { get; set; } = 200;
    /// <summary>Maximum cells in a returned table.</summary>
    public int MaxTableCells { get; set; } = 10_000;
    /// <summary>Maximum columns in a returned table. Smaller bounds reduce the rectangular generation schema's context cost.</summary>
    public int MaxTableColumns { get; set; } = 32;
    /// <summary>Maximum aggregate encoded image bytes per request.</summary>
    public int MaxImageBytes { get; set; } = 8 * 1024 * 1024;
    /// <summary>Maximum aggregate image pixels per request.</summary>
    public long MaxImagePixels { get; set; } = 20_000_000;
    /// <summary>Total wall-clock deadline for inference and validation across every batch.</summary>
    public TimeSpan Timeout { get; set; } = TimeSpan.FromMinutes(3);

    internal void Validate() {
        if (MaxInputBytes is < 1 or > 268_435_456 || MaxDocumentCharacters is < 1 or > 20_000_000
            || MaxEvidenceMetadataCharacters is < 1 or > 20_000_000
            || MaxDocumentBlocks is < 1 or > 200_000 || MaxPages is < 1 or > 10_000 || MaxDocumentImages is < 1 or > 10_000
            || MaxRequestCharacters is < 4096 or > 2_000_000 || MaxResponseCharacters is < 1024 or > 2_000_000
            || MaxSynthesisPasses is < 1 or > 8 || MaxRequests is < 1 or > 256 || ReservedSynthesisRequests is < 0 or > 255 || MaxResultItems is < 1 or > 200
            || MaxTableCells is < 1 or > 100_000 || MaxTableColumns is < 1 or > 100 || MaxImageBytes is < 1 or > 67_108_864
            || MaxImagePixels is < 1 or > 100_000_000 || Timeout <= TimeSpan.Zero || Timeout > TimeSpan.FromHours(1))
            throw new ArgumentOutOfRangeException(nameof(OfficeAILimits), "Document AI limits are outside the supported bounds.");
    }
}
