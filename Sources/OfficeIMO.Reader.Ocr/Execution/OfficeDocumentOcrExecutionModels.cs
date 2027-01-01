using OfficeIMO.Ocr;

namespace OfficeIMO.Reader;

/// <summary>One Reader candidate recognition paired with its engine-neutral OCR output.</summary>
public sealed class OfficeDocumentOcrRecognition {
    /// <summary>Structural document identity in a tree execution (root, root/n0, and so on).</summary>
    public string DocumentId { get; set; } = "root";
    /// <summary>Source or virtual container path of the recognized document.</summary>
    public string? DocumentPath { get; set; }
    /// <summary>Candidate identifier.</summary>
    public string CandidateId { get; set; } = string.Empty;
    /// <summary>Resolved asset identifier.</summary>
    public string AssetId { get; set; } = string.Empty;
    /// <summary>Engine output, including detailed spans and provider diagnostics.</summary>
    public OcrResult Result { get; set; } = new OcrResult();
}

/// <summary>Controls bounded execution of an optional OCR engine over a document read result.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeDocumentOcrExecutionOptions {
    /// <summary>Language or provider-specific language expression requested for every candidate.</summary>
    public string? Language { get; set; }

    /// <summary>
    /// Maximum candidates considered in one execution. Defaults to 10,000, which leaves room for long scans and still caps the
    /// calls to a paid service. Candidates over the limit are reported and stay pending.
    /// </summary>
    public int MaxCandidates { get; set; } = 10_000;

    /// <summary>Maximum payload size passed to the engine for one candidate. Defaults to 25 MiB.</summary>
    public long MaxInputBytesPerCandidate { get; set; } = 25L * 1024L * 1024L;

    /// <summary>Maximum combined payload size passed to the engine. Defaults to 2 GiB.</summary>
    public long MaxTotalInputBytes { get; set; } = 2L * 1024L * 1024L * 1024L;

    /// <summary>Maximum concurrent engine calls. Defaults to 1 and is forced to 1 for engines that do not advertise concurrency.</summary>
    public int MaxDegreeOfParallelism { get; set; } = 1;

    /// <summary>Maximum duration allowed for one engine call. Defaults to two minutes.</summary>
    public TimeSpan CandidateTimeout { get; set; } = TimeSpan.FromMinutes(2);

    /// <summary>Shared deadline for admitting and waiting for engine calls, including nested documents. Defaults to 24 hours, because <see cref="CandidateTimeout"/> ends a hanging call and three of them in a row end the recognition. Text recognized before the deadline is kept. Local normalization and projection can finish after this deadline.</summary>
    public TimeSpan TotalTimeout { get; set; } = TimeSpan.FromHours(24);

    /// <summary>Maximum documents visited by ApplyOcrTreeAsync, including the root. Defaults to 10,000.</summary>
    public int MaxDocuments { get; set; } = 10_000;

    /// <summary>Maximum nested depth visited by ApplyOcrTreeAsync; the root has depth zero. Values from zero through 64 are accepted; defaults to eight.</summary>
    public int MaxNestedDepth { get; set; } = 8;

    /// <summary>Maximum recognized text characters retained across the entire execution. Defaults to 64 Mi characters.</summary>
    public int MaxTotalRecognizedCharacters { get; set; } = 64 * 1024 * 1024;

    /// <summary>Maximum detailed spans retained across the entire execution. Defaults to 2,000,000.</summary>
    public int MaxTotalSpans { get; set; } = 2_000_000;

    /// <summary>Maximum span text and metadata characters retained across the entire execution. Defaults to 64 Mi characters.</summary>
    public int MaxTotalSpanCharacters { get; set; } = 64 * 1024 * 1024;

    /// <summary>Maximum recognized text characters accepted from one engine response. Defaults to 1,000,000.</summary>
    public int MaxRecognizedCharactersPerCandidate { get; set; } = 1_000_000;

    /// <summary>Maximum detailed spans accepted from one engine response. Defaults to 100,000.</summary>
    public int MaxSpansPerCandidate { get; set; } = 100_000;

    /// <summary>Maximum aggregate characters retained across span text and span metadata. Defaults to 4 Mi characters.</summary>
    public int MaxSpanCharactersPerCandidate { get; set; } = 4 * 1024 * 1024;

    /// <summary>Maximum aggregate characters retained in result provider, model, and language metadata. Defaults to 16 Ki characters.</summary>
    public int MaxResultMetadataCharactersPerCandidate { get; set; } = 16 * 1024;

    /// <summary>Maximum provider diagnostics retained from one engine response. Defaults to 1,000.</summary>
    public int MaxProviderDiagnosticsPerCandidate { get; set; } = 1_000;

    /// <summary>Maximum aggregate provider diagnostic code, message, and source characters. Defaults to 1 Mi characters.</summary>
    public int MaxProviderDiagnosticCharactersPerCandidate { get; set; } = 1 * 1024 * 1024;

    /// <summary>Maximum aggregate provider diagnostic attributes retained per candidate. Defaults to 10,000.</summary>
    public int MaxProviderDiagnosticAttributesPerCandidate { get; set; } = 10_000;

    /// <summary>Maximum aggregate provider diagnostic attribute key and value characters. Defaults to 1 Mi characters.</summary>
    public int MaxProviderDiagnosticAttributeCharactersPerCandidate { get; set; } = 1 * 1024 * 1024;

    /// <summary>
    /// Whether images that lean by about 1 to 15 degrees, lie on their side or are upside down are straightened for the engine.
    /// Defaults to true. An image is changed only when its lines of text show the angle clearly, and it is turned only by an engine
    /// that detects orientation, which can take one or two extra engine calls for that image. Positions are always those of the original image.
    /// </summary>
    public bool StraightenScans { get; set; } = true;

    /// <summary>Whether one provider failure should become a diagnostic while remaining candidates continue.</summary>
    public bool ContinueOnError { get; set; } = true;

    /// <summary>Whether a declared asset payload hash must match before bytes are passed to an engine.</summary>
    public bool RequirePayloadHashMatch { get; set; } = true;

    /// <summary>Provider-specific scalar options copied into every engine request.</summary>
    public IReadOnlyDictionary<string, string> ProviderOptions { get; set; } = new Dictionary<string, string>(StringComparer.Ordinal);

    /// <summary>Controls how recognized text is merged into the shared read result.</summary>
    public OfficeDocumentOcrEnrichmentOptions EnrichmentOptions { get; set; } = new OfficeDocumentOcrEnrichmentOptions();

    /// <summary>Creates an independent execution configuration snapshot.</summary>
    public OfficeDocumentOcrExecutionOptions Clone() {
        OfficeDocumentOcrEnrichmentOptions enrichment = EnrichmentOptions ?? new OfficeDocumentOcrEnrichmentOptions();
        return new OfficeDocumentOcrExecutionOptions {
            Language = Language,
            MaxCandidates = MaxCandidates,
            MaxInputBytesPerCandidate = MaxInputBytesPerCandidate,
            MaxTotalInputBytes = MaxTotalInputBytes,
            MaxDegreeOfParallelism = MaxDegreeOfParallelism,
            CandidateTimeout = CandidateTimeout,
            TotalTimeout = TotalTimeout,
            MaxDocuments = MaxDocuments,
            MaxNestedDepth = MaxNestedDepth,
            MaxTotalRecognizedCharacters = MaxTotalRecognizedCharacters,
            MaxTotalSpans = MaxTotalSpans,
            MaxTotalSpanCharacters = MaxTotalSpanCharacters,
            MaxRecognizedCharactersPerCandidate = MaxRecognizedCharactersPerCandidate,
            MaxSpansPerCandidate = MaxSpansPerCandidate,
            MaxSpanCharactersPerCandidate = MaxSpanCharactersPerCandidate,
            MaxResultMetadataCharactersPerCandidate = MaxResultMetadataCharactersPerCandidate,
            MaxProviderDiagnosticsPerCandidate = MaxProviderDiagnosticsPerCandidate,
            MaxProviderDiagnosticCharactersPerCandidate = MaxProviderDiagnosticCharactersPerCandidate,
            MaxProviderDiagnosticAttributesPerCandidate = MaxProviderDiagnosticAttributesPerCandidate,
            MaxProviderDiagnosticAttributeCharactersPerCandidate = MaxProviderDiagnosticAttributeCharactersPerCandidate,
            StraightenScans = StraightenScans,
            ContinueOnError = ContinueOnError,
            RequirePayloadHashMatch = RequirePayloadHashMatch,
            ProviderOptions = ProviderOptions == null
                ? new Dictionary<string, string>(StringComparer.Ordinal)
                : ProviderOptions.ToDictionary(static pair => pair.Key, static pair => pair.Value, StringComparer.Ordinal),
            EnrichmentOptions = new OfficeDocumentOcrEnrichmentOptions {
                RemoveResolvedCandidates = enrichment.RemoveResolvedCandidates,
                RemoveResolvedOcrNeededDiagnostics = enrichment.RemoveResolvedOcrNeededDiagnostics,
                AppendRecognizedTextToMarkdown = enrichment.AppendRecognizedTextToMarkdown,
                BlockKind = enrichment.BlockKind
            }
        };
    }
}

/// <summary>Observable counters from one bounded OCR execution.</summary>
public sealed class OfficeDocumentOcrExecutionReport {
    /// <summary>Documents visited, including documents without candidates.</summary>
    public int DocumentCount { get; internal set; }
    /// <summary>Nested entry points skipped by document or depth limits; their contents remain pending.</summary>
    public int SkippedDocumentCount { get; internal set; }
    /// <summary>Configured engine identifier.</summary>
    public string EngineId { get; internal set; } = string.Empty;

    /// <summary>Total candidates in the source read result.</summary>
    public int CandidateCount { get; internal set; }

    /// <summary>Candidates selected before asset and payload validation.</summary>
    public int SelectedCandidateCount { get; internal set; }

    /// <summary>Candidates whose payloads were passed to the engine.</summary>
    public int AttemptedCandidateCount { get; internal set; }

    /// <summary>Engine calls that returned non-empty recognized text.</summary>
    public int RecognizedCandidateCount { get; internal set; }

    /// <summary>Successful engine calls that returned no recognized text.</summary>
    public int EmptyCandidateCount { get; internal set; }

    /// <summary>Candidates skipped by configured limits, validation checks, or engine capacity held by a timed-out call.</summary>
    public int SkippedCandidateCount { get; internal set; }

    /// <summary>Engine calls that failed and were converted to diagnostics.</summary>
    public int FailedCandidateCount { get; internal set; }

    /// <summary>Detailed line spans returned by successful engine calls.</summary>
    public int LineSpanCount { get; internal set; }

    /// <summary>Detailed word spans returned by successful engine calls.</summary>
    public int WordSpanCount { get; internal set; }

    /// <summary>Detailed character spans returned by successful engine calls.</summary>
    public int CharacterSpanCount { get; internal set; }

    /// <summary>Total validated payload bytes passed to the engine.</summary>
    public long InputBytes { get; internal set; }

    /// <summary>Maximum concurrency actually used for this engine instance.</summary>
    public int EffectiveDegreeOfParallelism { get; internal set; }
}

/// <summary>Document, detailed recognition output, diagnostics, and counters from optional OCR execution.</summary>
public sealed class OfficeDocumentOcrExecutionResult {
    /// <summary>Document enriched with successfully recognized text.</summary>
    public OfficeDocumentReadResult Document { get; init; } = new OfficeDocumentReadResult();

    /// <summary>Successful engine responses in source candidate order, including empty-text responses.</summary>
    public IReadOnlyList<OfficeDocumentOcrRecognition> Recognitions { get; init; } = Array.Empty<OfficeDocumentOcrRecognition>();

    /// <summary>Execution, provider, validation, and limit diagnostics emitted during this run.</summary>
    public IReadOnlyList<OfficeDocumentDiagnostic> Diagnostics { get; init; } = Array.Empty<OfficeDocumentDiagnostic>();

    /// <summary>Observable execution counters.</summary>
    public OfficeDocumentOcrExecutionReport Report { get; init; } = new OfficeDocumentOcrExecutionReport();
}
