using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Reader;

namespace OfficeIMO.AI;

/// <summary>Immutable text observation projected from Reader; its identifier is scoped to the evidence snapshot hash.</summary>
public sealed record OfficeAIEvidence(string Id, string Kind, string Text, [property: System.Text.Json.Serialization.JsonPropertyName("page")] int? PageNumber, string? SourceBlockId) {
    /// <summary>Immutable recognition provenance; null means unknown, not verified native text.</summary>
    public OfficeDocumentRecognitionEvidence? Recognition { get; init; }

    /// <summary>Gets the Reader anchor shared by source placeholders and their table observations, when available.</summary>
    public string? SourceAnchor { get; init; }
    /// <summary>Immutable Reader source location; model output cannot replace it.</summary>
    public OfficeAISourceLocation? SourceLocation { get; init; }
    /// <summary>Original source geometry where the Reader supplied it, in source coordinate units.</summary>
    public OfficeAIRegion? Region { get; init; }
}

/// <summary>Immutable source geometry; no model-generated coordinates are admitted.</summary>
public sealed record OfficeAIRegion(double X, double Y, double Width, double Height);

/// <summary>Immutable bounded source evidence. Original Reader objects and caller streams are not retained.</summary>
public sealed class OfficeAIDocument {
    private OfficeAIDocument(string hash, int sourceByteLength, OfficeAIEvidence[] evidence, int[] pages, OfficeAIImage[] images,
        string pageProvenance, bool hasSourceDiagnostics) {
        SourceHash = hash;
        SourceLength = sourceByteLength;
        Evidence = Array.AsReadOnly(evidence);
        Pages = Array.AsReadOnly(pages);
        Images = Array.AsReadOnly(images);
        PageProvenance = pageProvenance;
        HasSourceDiagnostics = hasSourceDiagnostics;
        SnapshotHash = Convert.ToHexString(SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(new OfficeAISnapshotPayload(hash, evidence.Select(OfficeAISnapshotEvidence.From), pages, pageProvenance, hasSourceDiagnostics,
            images.Select(image => new OfficeAISnapshotImage(image.Id, image.PageNumber, image.ContentType, image.Width, image.Height, image.ContentHash))),
            OfficeAIJsonContext.Default.OfficeAISnapshotPayload))).ToLowerInvariant();
    }

    /// <summary>SHA-256 of the exact captured source bytes.</summary>
    public string SourceHash { get; }
    /// <summary>SHA-256 binding source bytes to this exact evidence projection, page metadata, image payload identities and coverage state.</summary>
    public string SnapshotHash { get; }
    /// <summary>Number of original bytes captured for this snapshot.</summary>
    public long SourceLength { get; }
    /// <summary>Immutable text observations in source order.</summary>
    public IReadOnlyList<OfficeAIEvidence> Evidence { get; }
    /// <summary>All known one-based pages, including pages without text.</summary>
    public IReadOnlyList<int> Pages { get; }
    /// <summary>Explicit inline images supplied by the source/rendering owner.</summary>
    public IReadOnlyList<OfficeAIImage> Images { get; }
    /// <summary>Reader's native/computed/explicit/unknown page provenance.</summary>
    public string PageProvenance { get; }
    /// <summary>True when the source or a nested document reports limitations, pending OCR or truncated content; AI cannot certify complete source reconstruction.</summary>
    public bool HasSourceDiagnostics { get; }

    /// <summary>Reads and fingerprints a bounded source snapshot. The caller retains ownership of the stream.</summary>
    public static async Task<OfficeAIDocument> ReadAsync(OfficeDocumentReader reader, Stream source, string sourceName,
        OfficeAILimits? limits = null, ReaderOptions? readerOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(reader);
        ArgumentNullException.ThrowIfNull(source);
        limits = (limits ?? new()) with { }; limits.Validate();
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        deadline.CancelAfter(limits.Timeout);
        CancellationToken token = deadline.Token;
        Task<OfficeAIDocument> pending = Task.Run(async () => {
            token.ThrowIfCancellationRequested();
            byte[] bytes = await ReadBoundedAsync(source, (int)limits.MaxInputBytes, token).ConfigureAwait(false);
            OfficeDocumentReadResult result = await reader.ReadDocumentAsync(bytes, sourceName, readerOptions, token).ConfigureAwait(false);
            token.ThrowIfCancellationRequested();
            return FromReadResult(bytes, result, limits: limits);
        });
        _ = pending.ContinueWith(task => { _ = task.Exception; }, CancellationToken.None,
            TaskContinuationOptions.OnlyOnFaulted | TaskContinuationOptions.ExecuteSynchronously, TaskScheduler.Default);
        return await pending.WaitAsync(token).ConfigureAwait(false);
    }

    /// <summary>
    /// Captures a trusted adapter's read result and optional page images for the supplied original bytes.
    /// The adapter must enforce source permissions and ensure readback/images describe those bytes.
    /// This method copies observations; later mutations of the Reader result cannot change evidence.
    /// </summary>
    public static OfficeAIDocument FromReadResult(byte[] sourceBytes, OfficeDocumentReadResult document,
        IEnumerable<OfficeAIImage>? images = null, OfficeAILimits? limits = null) {
        ArgumentNullException.ThrowIfNull(sourceBytes);
        ArgumentNullException.ThrowIfNull(document);
        limits = (limits ?? new()) with { }; limits.Validate();
        if (sourceBytes.Length is 0 || sourceBytes.Length > limits.MaxInputBytes)
            throw new ArgumentOutOfRangeException(nameof(sourceBytes), "Source exceeds the snapshot byte limit or is empty.");
        if (document.Diagnostics.Any(item => item.Severity == OfficeDiagnosticSeverity.Error))
            throw new InvalidDataException("The source reader reported an error; resolve it before model processing.");
        var evidence = new List<OfficeAIEvidence>();
        var pages = new SortedSet<int>();
        long characters = 0;
        long metadataCharacters = 0;
        void AddPage(int page) {
            if (page < 1) throw new InvalidDataException("Source page must be a positive one-based number.");
            pages.Add(page);
            if (pages.Count > limits.MaxPages) throw new OfficeLimitExceededException("ai", "MaxPages", limits.MaxPages, message: "Source page count exceeds the configured limit.");
        }
        void Add(string kind, string text, int? page, string? blockId = null, OfficeDocumentRegion? region = null, string? sourceAnchor = null, ReaderLocation? location = null, int? rowIndex = null, OfficeDocumentRecognitionEvidence? recognition = null) {
            if (page.HasValue) AddPage(page.Value);
            if (string.IsNullOrWhiteSpace(text)) return;
            characters += text.Length;
            if (characters > limits.MaxDocumentCharacters || evidence.Count >= limits.MaxDocumentBlocks)
                throw new OfficeLimitExceededException("ai",
                    characters > limits.MaxDocumentCharacters ? nameof(limits.MaxDocumentCharacters) : nameof(limits.MaxDocumentBlocks),
                    characters > limits.MaxDocumentCharacters ? limits.MaxDocumentCharacters : limits.MaxDocumentBlocks, message: "Source observations exceed the configured document limits.");
            OfficeAISourceLocation sourceLocation = OfficeAISourceLocation.FromReader(location, document.Source?.Path, rowIndex);
            static int Length(string? value) => value?.Length ?? 0;
            metadataCharacters += Length(kind) + Length(blockId) + Length(sourceAnchor)
                + Length(sourceLocation.Path) + Length(sourceLocation.Sheet) + Length(sourceLocation.A1Range)
                + Length(recognition?.Provider) + Length(recognition?.Model) + Length(recognition?.Language);
            if (metadataCharacters > limits.MaxEvidenceMetadataCharacters)
                throw new OfficeLimitExceededException("ai", "MaxEvidenceMetadataCharacters", limits.MaxEvidenceMetadataCharacters, message: "Source evidence metadata exceeds the configured character limit.");
            evidence.Add(new OfficeAIEvidence("e" + (evidence.Count + 1), kind, text, page, blockId) {
                Recognition = recognition,
                SourceAnchor = sourceAnchor,
                SourceLocation = sourceLocation,
                Region = region is null ? null : new(region.X, region.Y, region.Width, region.Height)
            });
        }
        foreach (OfficeDocumentPage page in document.Pages) {
            if ((page.ResolvedLocation.PageNumber) is int number) AddPage(number);
        }
        var content = document.EnumerateContent().ToArray();
        var tableScopes = content.Where(item => item.Table is not null).Select(item => item.Location).ToArray();
        var pageTableCounts = tableScopes.GroupBy(location => (location?.Path ?? "", location?.PageNumber, location?.SourceBlockIndex))
            .ToDictionary(group => group.Key, group => group.Count());
        var documentTableCounts = tableScopes.GroupBy(location => location?.Path ?? "")
            .ToDictionary(group => group.Key, group => group.Count(), StringComparer.Ordinal);
        // OCR may normalize pre-existing fallback chunks into blocks to preserve their text.
        // Their original chunk still owns adapter-specific notice and table-only semantics.
        bool hasChunkBlocks = content.Any(item => item.Block?.Kind == "chunk");
        var chunkProjections = (hasChunkBlocks ? document.Chunks : Array.Empty<ReaderChunk>())
            .Select((chunk, index) => (Id: OfficeDocumentModelTraversal.BuildFallbackChunkBlockId(chunk, index), Chunk: chunk))
            .ToLookup(projection => projection.Id, StringComparer.Ordinal);
        void AddChunk(ReaderChunk chunk, ReaderLocation? sourceLocation) {
            // The PDF adapter reserves these kinds for generated notices/placeholders.
            // Other adapters use the same words for real semantic source content.
            if (chunk.Kind == ReaderInputKind.Pdf && chunk.Location?.SourceBlockKind is "warning" or "visual") return;
            // Retain table-only fallback text when the structured source scope is incomplete.
            if (chunk.Kind == ReaderInputKind.Pdf && chunk.Location is { SourceBlockKind: "table" } location
                && chunk.Diagnostics is { TableCount: > 0 } diagnostics) {
                int captured = location.PageNumber.HasValue
                    ? pageTableCounts.GetValueOrDefault((location.Path ?? "", location.PageNumber, location.SourceBlockIndex))
                    : documentTableCounts.GetValueOrDefault(location.Path ?? "");
                if (captured == diagnostics.TableCount) return;
            }
            Add("chunk", chunk.Text, sourceLocation?.PageNumber, chunk.Id, sourceAnchor: sourceLocation?.BlockAnchor, location: sourceLocation);
        }
        int tableIndex = 0;
        foreach (OfficeDocumentContentItem item in content) {
            if (item.Block is { } block) {
                ReaderChunk? projection = block.Kind == "chunk" ? chunkProjections[block.Id].Select(pair => pair.Chunk)
                    .FirstOrDefault(chunk => chunk.Text == block.Text && OfficeDocumentModelTraversal.SameContainerWhenKnown(
                        chunk.Location ?? new ReaderLocation(), item.Location ?? new ReaderLocation())) : null;
                if (projection is not null) AddChunk(projection, item.Location);
                else Add(block.Kind, block.Text, item.Location?.PageNumber, block.Id, block.Region, item.Location?.BlockAnchor, item.Location, recognition: block.Recognition);
                continue;
            }
            if (item.Chunk is { } chunk) {
                AddChunk(chunk, item.Location);
                continue;
            }
            ReaderTable table = item.Table!;
            // Preserve table identity and empty headers; keep every row beside its table in source order.
            tableIndex++;
            if (table.Columns.Count > limits.MaxTableCells || table.Rows.Sum(row => (long)row.Count) > limits.MaxTableCells)
                throw new OfficeLimitExceededException("ai", "MaxTableCells", limits.MaxTableCells, message: "Source table exceeds the configured cell limit.");
            int? tablePage = item.Location?.PageNumber;
            string? anchor = item.Location?.BlockAnchor;
            string tableId = string.IsNullOrWhiteSpace(anchor) ? $"table-{tableIndex}" : anchor;
            string title = string.IsNullOrWhiteSpace(table.Title) ? "" : table.Title + "\n";
            Add("table", title + string.Join(" | ", table.Columns), tablePage, tableId, sourceAnchor: anchor, location: item.Location);
            int rowIndex = 0;
            foreach (IReadOnlyList<string> row in table.Rows) {
                rowIndex++;
                if (row.Count > limits.MaxTableCells) throw new OfficeLimitExceededException("ai", "MaxTableCells", limits.MaxTableCells, message: "Source table row exceeds the configured cell limit.");
                string text = string.Join(" | ", row.Select((value, column) =>
                    (column < table.Columns.Count ? table.Columns[column] : "Column " + (column + 1)) + ": " + value));
                Add("table-row", title + text, tablePage, $"{tableId}-row-{rowIndex}", sourceAnchor: anchor, location: item.Location, rowIndex: rowIndex);
            }
        }
        var imageList = new List<OfficeAIImage>();
        var imageIds = new HashSet<string>(StringComparer.Ordinal);
        long totalImageBytes = 0;
        foreach (OfficeAIImage image in images ?? Array.Empty<OfficeAIImage>()) {
            ArgumentNullException.ThrowIfNull(image);
            if (imageList.Count >= limits.MaxDocumentImages || !imageIds.Add(image.Id)
                || evidence.Any(item => item.Id == image.Id)) throw new ArgumentException("Image identities or page bounds are invalid.", nameof(images));
            totalImageBytes += image.Length;
            if (totalImageBytes > limits.MaxInputBytes) throw new OfficeLimitExceededException("ai", "MaxInputBytes", limits.MaxInputBytes, message: "Aggregate image evidence exceeds the snapshot byte limit.");
            imageList.Add(image); AddPage(image.PageNumber);
        }
        return new OfficeAIDocument(Convert.ToHexString(SHA256.HashData(sourceBytes)).ToLowerInvariant(), sourceBytes.Length, evidence.ToArray(),
            pages.ToArray(), imageList.ToArray(), document.GetPageProvenance().ToString(), HasIncompleteSource(document));
    }

    private static bool HasIncompleteSource(OfficeDocumentReadResult document) {
        var pending = new Stack<OfficeDocumentReadResult>();
        var visited = new HashSet<OfficeDocumentReadResult>(ReferenceEqualityComparer.Instance);
        pending.Push(document);
        while (pending.Count > 0) {
            OfficeDocumentReadResult current = pending.Pop();
            if (!visited.Add(current)) continue;
            if (current.Diagnostics.Any(diagnostic => diagnostic.Severity != OfficeDiagnosticSeverity.Information
                    || diagnostic.Category is not (OfficeDocumentDiagnosticCategory.Detection or OfficeDocumentDiagnosticCategory.Adapter))
                || current.Chunks.Any(chunk => chunk.Warnings?.Count > 0)
                || current.OcrCandidates.Count > 0 || current.Pages.Any(page => page.OcrCandidates.Count > 0)
                || current.Tables.Concat(current.Pages.SelectMany(page => page.Tables))
                    .Concat(current.Chunks.SelectMany(chunk => chunk.Tables ?? Array.Empty<ReaderTable>()))
                    .Any(table => table.Truncated || table.TotalRowCount > table.Rows.Count)) return true;
            // Containers already project child text into their source observations. Inspect rich
            // child limitations separately without adding the same text to the evidence again.
            foreach (OfficeDocumentNestedResult nested in current.NestedDocuments) pending.Push(nested.Document);
        }
        return false;
    }

    private static async Task<byte[]> ReadBoundedAsync(Stream source, int maximum, CancellationToken cancellationToken) {
        using var target = new MemoryStream();
        byte[] buffer = new byte[81920];
        while (true) {
            int read = await source.ReadAsync(buffer, cancellationToken).ConfigureAwait(false);
            if (read == 0) break;
            if (target.Length + read > maximum) throw new OfficeLimitExceededException("ai", "MaxInputBytes", maximum, message: "Source exceeds the snapshot byte limit.");
            target.Write(buffer, 0, read);
        }
        return target.ToArray();
    }
}
