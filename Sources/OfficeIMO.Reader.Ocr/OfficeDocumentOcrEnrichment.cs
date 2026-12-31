using System.Globalization;

namespace OfficeIMO.Reader;

/// <summary>
/// Recognized text returned by an external OCR provider for a candidate emitted by an OfficeIMO read result.
/// </summary>
public sealed class OfficeDocumentOcrTextResult {
    /// <summary>Optional detailed recognition checks. Provider identity fields below remain authoritative.</summary>
    public OfficeDocumentRecognitionEvidence? Recognition { get; init; }

    /// <summary>
    /// Identifier of the <see cref="OfficeDocumentOcrCandidate"/> this OCR result enriches.
    /// </summary>
    public string CandidateId { get; init; } = string.Empty;

    /// <summary>
    /// Plain recognized text for the candidate.
    /// </summary>
    public string Text { get; init; } = string.Empty;

    /// <summary>
    /// Optional confidence reported by the external OCR provider.
    /// </summary>
    public double? Confidence { get; init; }

    /// <summary>
    /// Optional BCP-47 language tag for the recognized text.
    /// </summary>
    public string? Language { get; init; }

    /// <summary>
    /// Optional provider or service name that produced the recognized text.
    /// </summary>
    public string? Provider { get; init; }

    /// <summary>
    /// Optional provider model or engine version.
    /// </summary>
    public string? Model { get; init; }
}

/// <summary>
/// Options controlling how OCR text is merged into a document read result.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeDocumentOcrEnrichmentOptions {
    /// <summary>
    /// Removes candidates that received OCR text from the enriched result's pending candidate list.
    /// </summary>
    public bool RemoveResolvedCandidates { get; set; } = true;

    /// <summary>
    /// Removes matching <c>ocr-needed</c> diagnostics for candidates that received OCR text.
    /// </summary>
    public bool RemoveResolvedOcrNeededDiagnostics { get; set; } = true;

    /// <summary>
    /// Adds recognized OCR text to the result-level Markdown payload, after the content of its page.
    /// </summary>
    public bool AppendRecognizedTextToMarkdown { get; set; } = true;

    /// <summary>
    /// Logical block kind assigned to OCR-enriched text blocks.
    /// </summary>
    public string BlockKind { get; set; } = "ocr-text";
}

/// <summary>
/// Result returned after applying external OCR text to a document read result.
/// </summary>
public sealed class OfficeDocumentOcrEnrichmentResult {
    /// <summary>
    /// Enriched document read result.
    /// </summary>
    public OfficeDocumentReadResult Document { get; init; } = new OfficeDocumentReadResult();

    /// <summary>
    /// Observable counters describing the OCR merge operation.
    /// </summary>
    public OfficeDocumentOcrEnrichmentReport Report { get; init; } = new OfficeDocumentOcrEnrichmentReport();
}

/// <summary>
/// Observable counters describing an OCR enrichment operation.
/// </summary>
public sealed class OfficeDocumentOcrEnrichmentReport {
    /// <summary>Total number of OCR candidates in the source read result.</summary>
    public int CandidateCount { get; init; }

    /// <summary>Number of external OCR results supplied by the caller.</summary>
    public int ResultCount { get; init; }

    /// <summary>Number of OCR results applied to matching candidates.</summary>
    public int AppliedResultCount { get; init; }

    /// <summary>Number of OCR candidates that still do not have recognized text.</summary>
    public int UnresolvedCandidateCount { get; init; }

    /// <summary>Number of supplied OCR results that did not match a candidate.</summary>
    public int UnmatchedResultCount { get; init; }

    /// <summary>Number of OCR text blocks added to the enriched result.</summary>
    public int EnrichedBlockCount { get; init; }

    /// <summary>Number of OCR text chunks added to the enriched result.</summary>
    public int EnrichedChunkCount { get; init; }

    /// <summary>Candidate identifiers that were enriched.</summary>
    public IReadOnlyList<string> AppliedCandidateIds { get; init; } = Array.Empty<string>();

    /// <summary>Supplied OCR result candidate identifiers that did not match a pending candidate.</summary>
    public IReadOnlyList<string> UnmatchedCandidateIds { get; init; } = Array.Empty<string>();
}

/// <summary>
/// Helpers for merging external OCR provider output into OfficeIMO read results.
/// </summary>
public static partial class OfficeDocumentOcrEnrichmentExtensions {
    /// <summary>
    /// Applies recognized OCR text to a document read result without requiring the core reader to run an OCR engine.
    /// </summary>
    /// <param name="result">Source read result containing OCR candidates.</param>
    /// <param name="ocrResults">Recognized OCR text keyed by candidate identifier.</param>
    /// <param name="options">Optional enrichment behavior.</param>
    /// <returns>An enriched read result plus observable merge counters.</returns>
    public static OfficeDocumentOcrEnrichmentResult ApplyOcrResults(this OfficeDocumentReadResult result, IEnumerable<OfficeDocumentOcrTextResult> ocrResults, OfficeDocumentOcrEnrichmentOptions? options = null) {
        ArgumentNullException.ThrowIfNull(result);
        ArgumentNullException.ThrowIfNull(ocrResults);

        OfficeDocumentOcrEnrichmentOptions effectiveOptions = options ?? new OfficeDocumentOcrEnrichmentOptions();
        OfficeDocumentOcrTextResult[] suppliedResults = ocrResults
            .Where(static item => item != null)
            .Where(static item => !string.IsNullOrWhiteSpace(item.CandidateId) && !string.IsNullOrWhiteSpace(KeepTextCharacters(item.Text)))
            .ToArray();
        Dictionary<string, OfficeDocumentOcrTextResult> suppliedByCandidate = suppliedResults
            .GroupBy(static item => item.CandidateId, StringComparer.Ordinal)
            .ToDictionary(static group => group.Key, static group => group.Last(), StringComparer.Ordinal);
        IReadOnlyList<OfficeDocumentOcrCandidate> candidates = NumberCandidates(OfficeDocumentOcrCandidates.Collect(result));
        var applied = new List<AppliedOcrText>();
        var unresolved = new List<OfficeDocumentOcrCandidate>();

        for (int i = 0; i < candidates.Count; i++) {
            OfficeDocumentOcrCandidate candidate = candidates[i];
            if (!string.IsNullOrWhiteSpace(candidate.Id) && suppliedByCandidate.TryGetValue(candidate.Id, out OfficeDocumentOcrTextResult? recognized)) {
                applied.Add(new AppliedOcrText(candidate, recognized, applied.Count));
            } else {
                unresolved.Add(candidate);
            }
        }

        HashSet<string> appliedIds = new HashSet<string>(applied.Select(static item => item.Candidate.Id), StringComparer.Ordinal);
        string[] unmatchedIds = suppliedByCandidate.Keys
            .Where(candidateId => !appliedIds.Contains(candidateId))
            .OrderBy(static candidateId => candidateId, StringComparer.Ordinal)
            .ToArray();
        OfficeDocumentBlock[] enrichedBlocks = applied.Select(item => BuildOcrBlock(result.Source, item, effectiveOptions)).ToArray();
        var replacedBlocks = new Dictionary<OfficeDocumentBlock, IReadOnlyList<OfficeDocumentBlock>>();
        var splits = new SplitParts();
        IReadOnlyList<OfficeDocumentBlock> blocks = enrichedBlocks.Length == 0 ? result.Blocks ?? Array.Empty<OfficeDocumentBlock>()
            : PlaceBlocks(PreserveFallbackBlocks(result), enrichedBlocks, result.Chunks, replacedBlocks, splits);
        ReaderChunk[] enrichedChunks = applied.Select(item => BuildOcrChunk(result, item)).ToArray();
        IReadOnlyList<ReaderChunk> chunks = PlaceChunks(result.Chunks, enrichedChunks, splits);
        IReadOnlyList<OfficeDocumentOcrCandidate> remaining = MovePlaces(effectiveOptions.RemoveResolvedCandidates ? unresolved : candidates, result.Chunks, splits);
        OfficeDocumentReadResult enriched = new OfficeDocumentReadResult {
            SchemaId = string.IsNullOrWhiteSpace(result.SchemaId) ? OfficeDocumentReadResultSchema.Id : result.SchemaId,
            SchemaVersion = result.SchemaVersion == 0 ? OfficeDocumentReadResultSchema.CurrentVersion : result.SchemaVersion,
            Kind = result.Kind,
            Source = result.Source ?? new OfficeDocumentSource(),
            CapabilitiesUsed = AppendCapability(result.CapabilitiesUsed, "officeimo.reader.ocr-enrichment"),
            Markdown = BuildMarkdown(result, applied, effectiveOptions),
            Html = result.Html,
            Json = result.Json,
            Chunks = chunks,
            Metadata = Append(result.Metadata, BuildOcrMetadata(applied, unresolved.Count, unmatchedIds.Length)),
            Pages = BuildPages(result.Kind, result.Pages, enrichedBlocks, replacedBlocks, remaining, FindPdfPaths(result.Chunks)),
            Blocks = blocks,
            Tables = result.Tables ?? Array.Empty<ReaderTable>(),
            Assets = result.Assets ?? Array.Empty<OfficeDocumentAsset>(),
            Links = result.Links ?? Array.Empty<OfficeDocumentLink>(),
            Forms = result.Forms ?? Array.Empty<OfficeDocumentFormField>(),
            NestedDocuments = result.NestedDocuments ?? Array.Empty<OfficeDocumentNestedResult>(),
            OcrCandidates = remaining,
            Visuals = result.Visuals ?? Array.Empty<ReaderVisual>(),
            Diagnostics = BuildDiagnostics(result.Kind, result.Diagnostics, candidates, unresolved, effectiveOptions)
        };

        return new OfficeDocumentOcrEnrichmentResult {
            Document = enriched,
            Report = new OfficeDocumentOcrEnrichmentReport {
                CandidateCount = candidates.Count,
                ResultCount = suppliedResults.Length,
                AppliedResultCount = applied.Count,
                UnresolvedCandidateCount = effectiveOptions.RemoveResolvedCandidates ? unresolved.Count : candidates.Count - applied.Count,
                UnmatchedResultCount = unmatchedIds.Length,
                EnrichedBlockCount = enrichedBlocks.Length,
                EnrichedChunkCount = enrichedChunks.Length,
                AppliedCandidateIds = applied.Select(static item => item.Candidate.Id).ToArray(),
                UnmatchedCandidateIds = unmatchedIds
            }
        };
    }

    private sealed class AppliedOcrText {
        public AppliedOcrText(OfficeDocumentOcrCandidate candidate, OfficeDocumentOcrTextResult result, int index) {
            Candidate = candidate;
            Result = result;
            Index = index;
            Text = KeepTextCharacters(result.Text).Trim();
        }

        public OfficeDocumentOcrCandidate Candidate { get; }

        public OfficeDocumentOcrTextResult Result { get; }

        public string Text { get; }

        public int Index { get; }
    }

    /// <summary>
    /// Keeps the characters that document text can hold. A form feed, vertical tab or next line character becomes a line break; other control
    /// characters except tab and line breaks, unpaired surrogates and U+FFFE and U+FFFF are removed. Clean text is returned as it is.
    /// </summary>
    internal static string KeepTextCharacters(string? text) {
        if (string.IsNullOrEmpty(text)) return string.Empty;
        System.Text.StringBuilder? builder = null;
        for (int index = 0; index < text!.Length; index++) {
            char character = text[index];
            int length = char.IsHighSurrogate(character) && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1]) ? 2 : 1;
            bool kept = length == 2 || character is >= ' ' and < '\uFFFE' and not (>= '\u007F' and <= '\u009F' or >= '\uD800' and <= '\uDFFF') or '\t' or '\r' or '\n';
            if (!kept) builder ??= new System.Text.StringBuilder(text.Length).Append(text, 0, index);
            if (kept) builder?.Append(text, index, length);
            else if (character is '\f' or '\v' or '\u0085') builder!.Append('\n');
            index += length - 1;
        }
        return builder?.ToString() ?? text;
    }

    private static OfficeDocumentBlock BuildOcrBlock(OfficeDocumentSource source, AppliedOcrText applied, OfficeDocumentOcrEnrichmentOptions options) {
        return new OfficeDocumentBlock {
            Id = BuildOcrObjectId(applied.Candidate.Id, "block"),
            Kind = string.IsNullOrWhiteSpace(options.BlockKind) ? "ocr-text" : options.BlockKind.Trim(),
            Text = applied.Text,
            Location = BuildOcrLocation(source, applied, "ocr-text"),
            Recognition = BuildRecognitionEvidence(applied.Result),
            Region = CloneRegion(applied.Candidate.Region)
        };
    }

    private static ReaderChunk BuildOcrChunk(OfficeDocumentReadResult result, AppliedOcrText applied) {
        string text = applied.Text;
        return new ReaderChunk {
            Id = BuildOcrObjectId(applied.Candidate.Id, "chunk"),
            Kind = result.Kind,
            Location = BuildOcrLocation(result.Source, applied, "ocr-text"),
            SourceId = result.Source?.SourceId,
            SourceHash = result.Source?.SourceHash,
            SourceLastWriteUtc = result.Source?.LastWriteUtc,
            SourceLength = result.Source?.Length,
            TokenEstimate = Math.Max(1, text.Length / 4),
            Text = text,
            Markdown = text
        };
    }

    private static ReaderLocation BuildOcrLocation(OfficeDocumentSource source, AppliedOcrText applied, string sourceBlockKind) {
        ReaderPicturePlace? place = applied.Candidate.Location?.PicturePlace;
        ReaderLocation location = CloneLocation(place?.Owner ?? applied.Candidate.Location);
        if (location.Path == null) {
            location.Path = source.Path;
        }

        location.PictureOrder = applied.Candidate.Order;
        location.SourceBlockKind = sourceBlockKind;
        location.BlockAnchor = BuildOcrObjectId(applied.Candidate.Id, "text");
        return location;
    }

    internal static IReadOnlyList<OfficeDocumentPage> BuildPages(ReaderInputKind kind, IReadOnlyList<OfficeDocumentPage>? pages, IReadOnlyList<OfficeDocumentBlock> enrichedBlocks,
        Dictionary<OfficeDocumentBlock, IReadOnlyList<OfficeDocumentBlock>> replacedBlocks, IReadOnlyList<OfficeDocumentOcrCandidate> remainingCandidates, HashSet<string?> pdfPaths) {
        if (pages == null || pages.Count == 0) {
            return Array.Empty<OfficeDocumentPage>();
        }

        var blocksByContainer = ReaderContainers.Group(enrichedBlocks, static block => block.Location);
        var candidatesByContainer = ReaderContainers.Group(remainingCandidates, static candidate => candidate.Location);
        OfficeDocumentPage[] enrichedPages = new OfficeDocumentPage[pages.Count];
        for (int i = 0; i < pages.Count; i++) {
            OfficeDocumentPage page = pages[i];
            var container = ReaderContainers.GetKey(page.Location);
            OfficeDocumentBlock[] pageBlocks = blocksByContainer[container]
                .Where(block => IsOnPage(block.Location, page.Location, kind))
                .ToArray();
            OfficeDocumentOcrCandidate[] pageCandidates = candidatesByContainer[container]
                .Where(candidate => IsOnPage(candidate.Location, page.Location, kind))
                .ToArray();
            enrichedPages[i] = new OfficeDocumentPage {
                Number = page.Number,
                Name = page.Name,
                Width = page.Width,
                Height = page.Height,
                RotationDegrees = page.RotationDegrees,
                Location = page.Location,
                Blocks = PlaceBlocks(page.Blocks, pageBlocks, replacedBlocks, pdfPaths),
                Tables = page.Tables ?? Array.Empty<ReaderTable>(),
                Assets = page.Assets ?? Array.Empty<OfficeDocumentAsset>(),
                Links = page.Links ?? Array.Empty<OfficeDocumentLink>(),
                Forms = page.Forms ?? Array.Empty<OfficeDocumentFormField>(),
                OcrCandidates = pageCandidates
            };
        }

        return enrichedPages;
    }

    private static IReadOnlyList<OfficeDocumentMetadataEntry> BuildOcrMetadata(IReadOnlyList<AppliedOcrText> applied, int unresolvedCount, int unmatchedCount) {
        var entries = new List<OfficeDocumentMetadataEntry>();
        AddCountMetadata(entries, "reader-ocr-applied-count", "reader.ocr", "AppliedCount", applied.Count);
        AddCountMetadata(entries, "reader-ocr-unresolved-candidate-count", "reader.ocr", "UnresolvedCandidateCount", unresolvedCount);
        AddCountMetadata(entries, "reader-ocr-unmatched-result-count", "reader.ocr", "UnmatchedResultCount", unmatchedCount);

        for (int i = 0; i < applied.Count; i++) {
            AppliedOcrText item = applied[i];
            entries.Add(new OfficeDocumentMetadataEntry {
                Id = "reader-ocr-applied-" + (i + 1).ToString("D4", CultureInfo.InvariantCulture),
                Category = "reader.ocr",
                Name = "AppliedCandidateId",
                Value = item.Candidate.Id,
                ValueType = "string",
                SourceObjectId = item.Candidate.Id,
                Location = item.Candidate.Location,
                Attributes = BuildOcrAttributes(item.Result)
            });
        }

        return entries;
    }

    private static IReadOnlyDictionary<string, string> BuildOcrAttributes(OfficeDocumentOcrTextResult result) {
        var attributes = new Dictionary<string, string>(StringComparer.Ordinal);
        if (!string.IsNullOrWhiteSpace(result.Provider)) {
            attributes["provider"] = result.Provider!.Trim();
        }

        if (!string.IsNullOrWhiteSpace(result.Model)) {
            attributes["model"] = result.Model!.Trim();
        }

        if (!string.IsNullOrWhiteSpace(result.Language)) {
            attributes["language"] = result.Language!.Trim();
        }

        if (result.Confidence.HasValue) {
            attributes["confidence"] = result.Confidence.Value.ToString("0.###", CultureInfo.InvariantCulture);
        }

        return attributes;
    }

    /// <summary>
    /// Rebuilds the warnings of the places that have candidates: one for every page that still has text to recognize, and one for
    /// every other candidate. A warning without a candidate stays, because nothing was recognized there.
    /// </summary>
    private static IReadOnlyList<OfficeDocumentDiagnostic> BuildDiagnostics(ReaderInputKind kind, IReadOnlyList<OfficeDocumentDiagnostic>? diagnostics,
        IReadOnlyList<OfficeDocumentOcrCandidate> candidates, IReadOnlyList<OfficeDocumentOcrCandidate> unresolved, OfficeDocumentOcrEnrichmentOptions options) {
        IReadOnlyList<OfficeDocumentDiagnostic> existing = diagnostics ?? Array.Empty<OfficeDocumentDiagnostic>();
        if (!options.RemoveResolvedOcrNeededDiagnostics) {
            return existing;
        }

        var candidatesByContainer = ReaderContainers.Group(candidates, static candidate => candidate.Location);
        var rebuilt = existing.Where(diagnostic => !IsOcrNeededDiagnostic(diagnostic) || (diagnostic.Location == null ? candidates.Count == 0
            : !candidatesByContainer[ReaderContainers.GetKey(diagnostic.Location)].Any(candidate => IsOnPage(candidate.Location, diagnostic.Location, kind)))).ToList();
        var pages = new HashSet<(char Kind, int Number, string? Name, int? Selection)>();
        foreach (OfficeDocumentOcrCandidate candidate in unresolved) {
            if (candidate.Location?.PageNumber == null || pages.Add(ReaderContainers.GetKey(candidate.Location, bySelection: kind == ReaderInputKind.Pdf))) {
                rebuilt.Add(BuildOcrNeededDiagnostic(candidate));
            }
        }

        return rebuilt.Count == 0 ? Array.Empty<OfficeDocumentDiagnostic>() : rebuilt.ToArray();
    }

    private static bool IsOcrNeededDiagnostic(OfficeDocumentDiagnostic diagnostic) =>
        string.Equals(diagnostic.Code, "ocr-needed", StringComparison.Ordinal);

    private static OfficeDocumentDiagnostic BuildOcrNeededDiagnostic(OfficeDocumentOcrCandidate candidate) =>
        new OfficeDocumentDiagnostic {
            Severity = OfficeDiagnosticSeverity.Warning,
            Category = OfficeDocumentDiagnosticCategory.Ocr,
            Code = "ocr-needed",
            Message = candidate.Reason ?? "OCR should be considered for this source region.",
            Source = "officeimo.reader.ocr",
            IsRecoverable = true,
            Location = candidate.Location
        };

    private static string? BuildMarkdown(OfficeDocumentReadResult result, IReadOnlyList<AppliedOcrText> applied, OfficeDocumentOcrEnrichmentOptions options) =>
        !options.AppendRecognizedTextToMarkdown || applied.Count == 0
            ? result.Markdown
            : PlaceMarkdown(result.Markdown, result.Chunks,
                applied.Select(item => (BuildOcrLocation(result.Source, item, "ocr-text"), item.Text)).ToArray());

    private static IReadOnlyList<string> AppendCapability(IReadOnlyList<string>? capabilities, string capability) {
        string[] existing = capabilities == null || capabilities.Count == 0 ? Array.Empty<string>() : capabilities.ToArray();
        if (existing.Contains(capability, StringComparer.Ordinal)) {
            return existing;
        }

        return existing.Concat(new[] { capability }).ToArray();
    }

    private static IReadOnlyList<T> Append<T>(IReadOnlyList<T>? existing, IReadOnlyList<T> appended) {
        if ((existing == null || existing.Count == 0) && appended.Count == 0) {
            return Array.Empty<T>();
        }

        if (existing == null || existing.Count == 0) {
            return appended.ToArray();
        }

        if (appended.Count == 0) {
            return existing;
        }

        return existing.Concat(appended).ToArray();
    }

    private static void AddCountMetadata(List<OfficeDocumentMetadataEntry> entries, string id, string category, string name, int count) {
        entries.Add(new OfficeDocumentMetadataEntry {
            Id = id,
            Category = category,
            Name = name,
            Value = count.ToString(CultureInfo.InvariantCulture),
            ValueType = "count"
        });
    }

    /// <summary>A PDF page can be selected more than once, and its content carries the index of the selection.</summary>
    private static bool IsOnPage(ReaderLocation? location, ReaderLocation? page, ReaderInputKind kind) =>
        IsSameContainer(location, page) && (kind != ReaderInputKind.Pdf || location!.SourceBlockIndex is null
            || page!.SourceBlockIndex is null || location.SourceBlockIndex == page.SourceBlockIndex);

    private static bool IsSameContainer(ReaderLocation? left, ReaderLocation? right) {
        if (left == null || right == null) {
            return false;
        }

        if (left.PageNumber.HasValue || right.PageNumber.HasValue) {
            return left.PageNumber == right.PageNumber;
        }

        if (left.Slide.HasValue || right.Slide.HasValue) {
            return left.Slide == right.Slide;
        }

        if (!string.IsNullOrWhiteSpace(left.Sheet) || !string.IsNullOrWhiteSpace(right.Sheet)) {
            return string.Equals(left.Sheet, right.Sheet, StringComparison.Ordinal);
        }

        return string.Equals(left.Path, right.Path, StringComparison.Ordinal);
    }

    private static string BuildOcrObjectId(string candidateId, string suffix) {
        string id = string.IsNullOrWhiteSpace(candidateId) ? "ocr-candidate" : candidateId.Trim();
        return id + "-" + suffix;
    }

    private static ReaderLocation CloneLocation(ReaderLocation? location) {
        if (location == null) {
            return new ReaderLocation();
        }

        return new ReaderLocation {
            Path = location.Path,
            BlockIndex = location.BlockIndex,
            LogicalOrder = location.LogicalOrder,
            PicturePlace = location.PicturePlace,
            PictureOrder = location.PictureOrder,
            SourceBlockIndex = location.SourceBlockIndex,
            StartLine = location.StartLine,
            EndLine = location.EndLine,
            NormalizedStartLine = location.NormalizedStartLine,
            NormalizedEndLine = location.NormalizedEndLine,
            HeadingPath = location.HeadingPath,
            HierarchyHeadingPath = location.HierarchyHeadingPath,
            HierarchyHeadingDisplayPath = location.HierarchyHeadingDisplayPath,
            HeadingSlug = location.HeadingSlug,
            SourceBlockKind = location.SourceBlockKind,
            BlockAnchor = location.BlockAnchor,
            Sheet = location.Sheet,
            A1Range = location.A1Range,
            Slide = location.Slide,
            PageNumber = location.PageNumber,
            TableIndex = location.TableIndex
        };
    }

    private static OfficeDocumentRegion? CloneRegion(OfficeDocumentRegion? region) {
        if (region == null) {
            return null;
        }

        return new OfficeDocumentRegion {
            X = region.X,
            Y = region.Y,
            Width = region.Width,
            Height = region.Height
        };
    }
}
