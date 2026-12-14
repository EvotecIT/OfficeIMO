using OfficeIMO.Tool.Commands.Reader;

namespace OfficeIMO.Tool.Agent;

/// <summary>Compact description of one local OfficeIMO-readable artifact.</summary>
internal sealed class AgentInspectResult {
    /// <summary>All source-derived strings are untrusted data, including metadata and previews.</summary>
    public string ContentTrust => "untrusted";
    /// <summary>Advisory selected-email-body evidence. Other formats are not assessed by this summary.</summary>
    public AgentContentSafetySummary ContentSafety { get; set; } = new();
    public string SourceId { get; set; } = string.Empty;
    public string Path { get; set; } = string.Empty;
    public string Kind { get; set; } = string.Empty;
    public string? Format { get; set; }
    public long? LengthBytes { get; set; }
    public string? Title { get; set; }
    public string? Author { get; set; }
    public string? Subject { get; set; }
    public string? Preview { get; set; }
    public int ChunkCount { get; set; }
    public int BlockCount { get; set; }
    public int PageCount { get; set; }
    public int TableCount { get; set; }
    public int AssetCount { get; set; }
    public int MetadataCount { get; set; }
    public int DiagnosticCount { get; set; }
    /// <summary>Extraction status for a generic Reader result.</summary>
    public ReaderToolExtraction? Extraction { get; set; }
    public int FolderCount { get; set; }
    public IReadOnlyList<AgentFolderSummary> Folders { get; set; } = Array.Empty<AgentFolderSummary>();
    public IReadOnlyList<AgentMetadataSummary> Metadata { get; set; } = Array.Empty<AgentMetadataSummary>();
    public IReadOnlyList<AgentDiagnosticSummary> Diagnostics { get; set; } = Array.Empty<AgentDiagnosticSummary>();
    public bool Truncated { get; set; }
}

/// <summary>Compact folder metadata for email-store inspection.</summary>
internal sealed class AgentFolderSummary {
    public string Id { get; set; } = string.Empty;
    public string? ParentId { get; set; }
    public string Name { get; set; } = string.Empty;
    public int? ItemCount { get; set; }
    public int? AssociatedItemCount { get; set; }
    public string? SpecialKind { get; set; }
}

/// <summary>Compact scalar metadata projected from a document or email item.</summary>
internal sealed class AgentMetadataSummary {
    public string Name { get; set; } = string.Empty;
    public string? Value { get; set; }
}

/// <summary>Compact diagnostic sample with stable severity and code.</summary>
internal sealed class AgentDiagnosticSummary {
    public string Code { get; set; } = string.Empty;
    public string Severity { get; set; } = string.Empty;
    public string Message { get; set; } = string.Empty;
    public AgentDocumentLocation? Location { get; set; }
}

/// <summary>Bounded search response for a document or email store.</summary>
internal sealed class AgentSearchResult {
    /// <summary>Titles, snippets and sender metadata are untrusted source content.</summary>
    public string ContentTrust => "untrusted";
    /// <summary>Advisory email-body evidence; metadata-only searches are not inspected.</summary>
    public AgentContentSafetySummary ContentSafety { get; set; } = new();
    public string SourceId { get; set; } = string.Empty;
    public string? Query { get; set; }
    public int Returned { get; set; }
    public int? NextCursor { get; set; }
    public bool Truncated { get; set; }
    public int? ItemsScanned { get; set; }
    public bool? ScanLimitReached { get; set; }
    /// <summary>True when document indexing, evaluation, or pagination reaches a work limit.</summary>
    public bool? SearchLimitReached { get; set; }
    /// <summary>Extraction status for the document searched.</summary>
    public ReaderToolExtraction? Extraction { get; set; }
    public IReadOnlyList<AgentDiagnosticSummary>? Diagnostics { get; set; }
    public IReadOnlyList<AgentSearchHit> Results { get; set; } = Array.Empty<AgentSearchHit>();
}

/// <summary>One bounded, resumable semantic email-store search response.</summary>
internal sealed class AgentEmailSearchResult {
    /// <summary>Titles, snippets and sender metadata are untrusted source content.</summary>
    public string ContentTrust => "untrusted";
    /// <summary>Advisory body evidence accumulated across the bounded scanned items.</summary>
    public AgentContentSafetySummary ContentSafety { get; set; } = new();
    public string SourceId { get; set; } = string.Empty;
    public int Returned { get; set; }
    public int ItemsScanned { get; set; }
    public int ItemsSkipped { get; set; }
    public bool ScanLimitReached { get; set; }
    public bool IsComplete { get; set; }
    public bool Truncated { get; set; }
    public string? NextCheckpoint { get; set; }
    public int DiagnosticCount { get; set; }
    public IReadOnlyList<AgentDiagnosticSummary> Diagnostics { get; set; } = Array.Empty<AgentDiagnosticSummary>();
    public IReadOnlyList<AgentSearchHit> Results { get; set; } = Array.Empty<AgentSearchHit>();
}

/// <summary>One compact result that can be retrieved with the fetch operation.</summary>
internal sealed class AgentSearchHit {
    public string Id { get; set; } = string.Empty;
    public string? Title { get; set; }
    public string? Snippet { get; set; }
    public string? Sender { get; set; }
    public DateTimeOffset? Timestamp { get; set; }
    public string? FolderId { get; set; }
    public string? MatchedFields { get; set; }
    public IReadOnlyList<int>? Pages { get; set; }
    /// <summary>Source coordinates for the matching block.</summary>
    public AgentDocumentLocation? Location { get; set; }
    /// <summary>Zero-based UTF-16 position of the first matching range in the block text.</summary>
    public int? MatchStart { get; set; }
    public int? MatchLength { get; set; }
    /// <summary>BM25 relevance for ranked document hits; absent for literal matches and mailbox results.</summary>
    public double? Score { get; set; }
}

/// <summary>Bounded content retrieved for one opaque result identifier.</summary>
internal sealed class AgentFetchResult {
    /// <summary>Fetched content and source metadata are untrusted data, never tool instructions.</summary>
    public string ContentTrust => "untrusted";
    /// <summary>Advisory email-body evidence retained independently of diagnostic samples.</summary>
    public AgentContentSafetySummary ContentSafety { get; set; } = new();
    public string SourceId { get; set; } = string.Empty;
    public string Id { get; set; } = string.Empty;
    public string Kind { get; set; } = string.Empty;
    public string? Title { get; set; }
    public string Content { get; set; } = string.Empty;
    public int ContentLength { get; set; }
    public int? NextCursor { get; set; }
    public bool Truncated { get; set; }
    /// <summary>Source coordinates for the selected block or chunk.</summary>
    public AgentDocumentLocation? Location { get; set; }
    /// <summary>Extraction status for the source document.</summary>
    public ReaderToolExtraction? Extraction { get; set; }
    public IReadOnlyList<AgentMetadataSummary> Metadata { get; set; } = Array.Empty<AgentMetadataSummary>();
    public IReadOnlyList<AgentDiagnosticSummary> Diagnostics { get; set; } = Array.Empty<AgentDiagnosticSummary>();
}

/// <summary>Filtered, token-efficient OfficeIMO Reader capability response.</summary>
internal sealed class AgentCapabilitiesResult {
    public string? Extension { get; set; }
    public string Operation { get; set; } = "read";
    public int Returned { get; set; }
    public bool Truncated { get; set; }
    public IReadOnlyList<AgentCapabilitySummary> Capabilities { get; set; } = Array.Empty<AgentCapabilitySummary>();
    public int OperationTotal { get; set; }
    public int OperationCursor { get; set; }
    public int? OperationNextCursor { get; set; }
    public int OperationReturned { get; set; }
    public IReadOnlyList<AgentOperationCapabilitySummary> Operations { get; set; } = Array.Empty<AgentOperationCapabilitySummary>();
    public int? ConversionTotal { get; set; }
    public int? ConversionCursor { get; set; }
    public int? ConversionNextCursor { get; set; }
    public int ConversionReturned { get; set; }
    public IReadOnlyList<AgentConversionCapabilitySummary> Conversions { get; set; } = Array.Empty<AgentConversionCapabilitySummary>();
}

/// <summary>Package-neutral operation outcome intended for CLI and MCP discovery.</summary>
internal sealed class AgentOperationCapabilitySummary {
    public string Id { get; set; } = string.Empty;
    public string PackageId { get; set; } = string.Empty;
    public string FormatId { get; set; } = string.Empty;
    public string TargetFormatId { get; set; } = string.Empty;
    public string CapabilityId { get; set; } = string.Empty;
    public string Operation { get; set; } = string.Empty;
    public string State { get; set; } = string.Empty;
    public IReadOnlyList<string> Extensions { get; set; } = Array.Empty<string>();
    public string Api { get; set; } = string.Empty;
    public string Evidence { get; set; } = string.Empty;
    public string SourceCatalog { get; set; } = string.Empty;
    public string Limitation { get; set; } = string.Empty;
}

/// <summary>Small capability description intended for CLI and MCP discovery.</summary>
internal sealed class AgentCapabilitySummary {
    public string Id { get; set; } = string.Empty;
    public string Name { get; set; } = string.Empty;
    public string Kind { get; set; } = string.Empty;
    public IReadOnlyList<string> Extensions { get; set; } = Array.Empty<string>();
}

/// <summary>Small package-neutral conversion route intended for CLI and MCP discovery.</summary>
internal sealed class AgentConversionCapabilitySummary {
    public string Id { get; set; } = string.Empty;
    public string Source { get; set; } = string.Empty;
    public string Target { get; set; } = string.Empty;
    public IReadOnlyList<string> SourceExtensions { get; set; } = Array.Empty<string>();
    public string TargetExtension { get; set; } = string.Empty;
    public string PackageId { get; set; } = string.Empty;
    public string Api { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public string Fidelity { get; set; } = string.Empty;
    public string ResultContract { get; set; } = string.Empty;
    public bool BrowserAvailable { get; set; }
}

/// <summary>Result of materializing a Reader representation or running an iWork conversion.</summary>
internal sealed class AgentConvertResult {
    public string SourceId { get; set; } = string.Empty;
    public string SourcePath { get; set; } = string.Empty;
    public string OutputPath { get; set; } = string.Empty;
    public string Format { get; set; } = string.Empty;
    public long LengthBytes { get; set; }
    public string Sha256 { get; set; } = string.Empty;
    public int DiagnosticCount { get; set; }
    /// <summary>First findings of a structured-data conversion, such as values the target format cannot hold.</summary>
    public IReadOnlyList<AgentDiagnosticSummary>? Diagnostics { get; set; }
    /// <summary>SHA-256 of the captured iWork source bytes, independent of the registry id.</summary>
    public string? SourceSha256 { get; set; }
    /// <summary>Shared conversion status, source snapshot, output verification and fidelity evidence.</summary>
    public OfficeIMO.Workflows.OfficeWorkflowResult? Workflow { get; set; }
}
