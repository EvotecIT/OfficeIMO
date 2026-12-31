using System.Globalization;
using System.Text;

namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    /// <summary>
    /// Reads a supported document file and returns the shared OfficeIMO read result envelope.
    /// </summary>
    /// <param name="path">Source file path.</param>
    /// <param name="options">Extraction options.</param>
    /// <param name="cancellationToken">Cancellation token.</param>
    public static OfficeDocumentReadResult ReadDocument(string path, ReaderOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        if (Directory.Exists(path)) return ReadDirectoryBundle(path, options, cancellationToken);
        if (!File.Exists(path)) throw new FileNotFoundException($"File '{path}' doesn't exist.", path);

        ReaderOptions opt = NormalizeOptions(options);
        using var readScope = ReaderReadScope.Enter(opt, captureDiagnostics: true);
        EnforceFileSize(path, ResolveInitialMaxInputBytes(path, opt));
        if (!TryResolvePathHandler(path, opt, cancellationToken,
                out ReaderHandlerDescriptor handler, out ReaderDetectionResult detection)) {
            throw CreateUnsupportedInputException(path, detection);
        }
        if (handler.ReadDocumentPath != null) {
            ReaderSource source = ReaderSource.FromPath(path, ShouldComputeSourceHash(handler, opt), cancellationToken, reuseHash: false);
            OfficeDocumentReadResult result = ValidateDocumentResult(handler.ReadDocumentPath(path, opt, cancellationToken), handler.Id);
            ValidateUnchangedPathSource(source, cancellationToken);
            return ReaderReadScope.Complete(ApplyDetectionDiagnostics(FinalizeHandlerDocumentResult(result, source, opt.ComputeHashes), detection));
        }

        ReaderChunk[] chunks = ReadResolvedPath(path, opt, handler, cancellationToken, out ReaderSource chunkSource);
        return ReaderReadScope.Complete(BuildChunkDocumentResult(
            chunks, path, handler.Kind, BuildDocumentSource(chunkSource, chunks), detection: detection));
    }

    /// <summary>
    /// Reads a supported document stream and returns the shared OfficeIMO read result envelope.
    /// </summary>
    /// <param name="stream">Source stream. This method does not close the stream.</param>
    /// <param name="sourceName">Optional source name used for kind detection and citations.</param>
    /// <param name="options">Extraction options.</param>
    /// <param name="cancellationToken">Cancellation token.</param>
    public static OfficeDocumentReadResult ReadDocument(Stream stream, string? sourceName = null, ReaderOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));

        ReaderOptions opt = NormalizeOptions(options);
        using var readScope = ReaderReadScope.Enter(opt, captureDiagnostics: true);
        string logicalSourceName = NormalizeLogicalSourceName(sourceName, "memory", opt.LocalPath);
        bool readInPlace = opt.LocalPath != null && opt.LocalPath == sourceName;
        Stream readStream = ReaderInputLimits.EnsureSeekableReadStream(
            stream,
            ResolveStreamMaxInputBytes(logicalSourceName, opt,
                stream.CanSeek),
            ResolveStreamInputLimitProbe(logicalSourceName, opt),
            cancellationToken,
            out bool ownsReadStream,
            readInPlace);
        try {
            bool hasCustomStreamHandler = TryResolveStreamHandler(
                readStream,
                logicalSourceName,
                opt,
                cancellationToken,
                out ReaderHandlerDescriptor customStreamHandler,
                out ReaderDetectionResult detection);
            if (!hasCustomStreamHandler) {
                throw CreateUnsupportedInputException(logicalSourceName, detection);
            }
            if (customStreamHandler.ReadDocumentStream != null) {
                ReaderSource source = ReaderSource.FromStream(readStream, logicalSourceName, "memory", opt,
                    ShouldComputeSourceHash(customStreamHandler, opt), cancellationToken, reuseHash: false);
                OfficeDocumentReadResult result = ValidateDocumentResult(
                    customStreamHandler.ReadDocumentStream(readStream, logicalSourceName, opt, cancellationToken),
                    customStreamHandler.Id);
                if (readInPlace) ValidateUnchangedOpenedSource(source, readStream, opt, cancellationToken);
                return ReaderReadScope.Complete(ApplyDetectionDiagnostics(FinalizeHandlerDocumentResult(result, source, opt.ComputeHashes), detection));
            }

            long position = readStream.Position;
            ReaderChunk[] chunks = ReadResolvedStream(
                readStream,
                logicalSourceName,
                opt,
                customStreamHandler,
                cancellationToken,
                out ReaderSource chunkSource);
            if (readInPlace) ValidateUnchangedOpenedSource(chunkSource, readStream, opt, cancellationToken);
            if (readStream.CanSeek) readStream.Position = position;
            return ReaderReadScope.Complete(BuildChunkDocumentResult(
                chunks,
                logicalSourceName,
                customStreamHandler.Kind,
                BuildDocumentSource(chunkSource, chunks),
                detection: detection));
        } finally {
            if (ownsReadStream) {
                readStream.Dispose();
            }
        }
    }

    private static IReadOnlyList<ReaderChunk> GetDocumentResultChunks(OfficeDocumentReadResult? result, string handlerId) {
        return ValidateDocumentResult(result, handlerId).Chunks ?? Array.Empty<ReaderChunk>();
    }

    private static OfficeDocumentReadResult ValidateDocumentResult(OfficeDocumentReadResult? result, string handlerId) {
        if (result == null) {
            throw new InvalidOperationException($"Reader handler '{handlerId}' returned a null document result.");
        }

        return result;
    }

    private static OfficeDocumentReadResult FinalizeHandlerDocumentResult(OfficeDocumentReadResult result, ReaderSource source, bool computeHashes) {
        result.Source ??= new OfficeDocumentSource();
        result.Source.Path ??= source.Path;
        result.Source.SourceId ??= source.SourceId;
        result.Source.SourceHash ??= source.SourceHash;
        result.Source.LastWriteUtc ??= source.LastWriteUtc;
        result.Source.Length ??= source.Length;

        IReadOnlyList<ReaderChunk> chunks = result.Chunks ?? Array.Empty<ReaderChunk>();
        for (int index = 0; index < chunks.Count; index++) source.Enrich(chunks[index], computeHashes);
        return result;
    }

    private static bool ShouldComputeSourceHash(ReaderHandlerDescriptor handler, ReaderOptions options) =>
        options.ComputeHashes && handler.SourceHashBehavior == ReaderSourceHashBehavior.InheritReaderOptions;

    /// <summary>
    /// Reads a supported document from bytes and returns the shared OfficeIMO read result envelope.
    /// </summary>
    /// <param name="bytes">Source bytes.</param>
    /// <param name="sourceName">Optional source name used for kind detection and citations.</param>
    /// <param name="options">Extraction options.</param>
    /// <param name="cancellationToken">Cancellation token.</param>
    public static OfficeDocumentReadResult ReadDocument(byte[] bytes, string? sourceName = null, ReaderOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bytes);
        using var ms = new MemoryStream(bytes, writable: false);
        return ReadDocument(ms, sourceName, options, cancellationToken);
    }

    private static OfficeDocumentReadResult BuildChunkDocumentResult(
        IReadOnlyList<ReaderChunk> chunks,
        string sourceName,
        ReaderInputKind fallbackKind,
        OfficeDocumentSource source,
        IReadOnlyList<OfficeDocumentAsset>? assets = null,
        ReaderDetectionResult? detection = null,
        IReadOnlyList<OfficeDocumentOcrCandidate>? ocrCandidates = null) {
        ReaderInputKind kind = fallbackKind != ReaderInputKind.Unknown || chunks.Count == 0
            ? fallbackKind : chunks[0].Kind;
        bool lean = IsTextAndMetadataProjection;
        ReaderTable[] tables = lean ? Array.Empty<ReaderTable>() : ExtractTables(chunks).ToArray();
        ReaderVisual[] visuals = lean ? Array.Empty<ReaderVisual>() : ExtractVisuals(chunks).ToArray();
        OfficeDocumentAsset[] assetArray = assets == null || assets.Count == 0 ? Array.Empty<OfficeDocumentAsset>() : assets.ToArray();
        OfficeDocumentBlock[] blocks = BuildChunkDocumentBlocks(chunks).ToArray();
        OfficeDocumentOcrCandidate[] candidateArray = lean ? Array.Empty<OfficeDocumentOcrCandidate>() : ocrCandidates == null
            ? BuildChunkDocumentOcrCandidates(blocks, assetArray).ToArray()
            : ocrCandidates.ToArray();
        IReadOnlyList<OfficeDocumentPage> pages = BuildChunkDocumentPages(chunks, blocks, tables, assetArray, candidateArray);

        return new OfficeDocumentReadResult {
            Kind = kind,
            Source = source,
            CapabilitiesUsed = BuildChunkDocumentCapabilities(kind),
            Markdown = lean ? null : BuildChunkDocumentMarkdown(chunks),
            Chunks = chunks,
            Metadata = BuildChunkDocumentMetadata(kind, chunks, blocks, tables, visuals, pages, assetArray),
            Pages = pages,
            Blocks = blocks,
            Tables = tables,
            Visuals = visuals,
            Diagnostics = BuildChunkDocumentDiagnostics(chunks, candidateArray, detection),
            Assets = assetArray,
            Links = Array.Empty<OfficeDocumentLink>(),
            Forms = Array.Empty<OfficeDocumentFormField>(),
            OcrCandidates = candidateArray
        };
    }

    private static IReadOnlyList<string> BuildChunkDocumentCapabilities(ReaderInputKind kind) {
        if (kind == ReaderInputKind.Unknown) {
            return new[] { "officeimo.reader" };
        }

        return new[] {
            "officeimo.reader",
            "officeimo.reader." + kind.ToString().ToLowerInvariant()
        };
    }

    private static OfficeDocumentSource BuildDocumentSource(ReaderSource source, IReadOnlyList<ReaderChunk> chunks) {
        // A container's root is the input itself. Child metadata belongs only to child chunks.
        ReaderChunk? rootChunk = chunks.FirstOrDefault(chunk =>
            string.Equals(chunk.SourceId, source.SourceId, StringComparison.Ordinal));
        OfficeDocumentSource result = source.ToDocumentSource();
        result.SourceHash ??= rootChunk?.SourceHash;
        return result;
    }

    internal static string? BuildChunkDocumentMarkdown(IReadOnlyList<ReaderChunk> chunks) {
        return JoinChunkMarkdown(
            chunks,
            static (chunk, _) => chunk.ContinuesPreviousChunk && chunk.Markdown == string.Empty
                ? null
                : string.IsNullOrWhiteSpace(chunk.Markdown) ? chunk.Text : chunk.Markdown);
    }

    private static string? JoinChunkMarkdown(
        IReadOnlyList<ReaderChunk> chunks,
        Func<ReaderChunk, int, string?> valueSelector) {
        StringBuilder? markdown = null;
        for (int index = 0; index < chunks.Count; index++) {
            ReaderChunk chunk = chunks[index];
            string? value = valueSelector(chunk, index);
            if (string.IsNullOrEmpty(value) ||
                (string.IsNullOrWhiteSpace(value) && !chunk.ContinuesPreviousChunk
                    && chunk.Kind != ReaderInputKind.Text && chunk.Kind != ReaderInputKind.Unknown)) continue;

            if (markdown == null) {
                markdown = new StringBuilder(value!.Length);
            } else if (!chunk.ContinuesPreviousChunk) {
                markdown.AppendLine().AppendLine();
            }
            markdown.Append(value);
        }
        return markdown?.ToString();
    }

    /// <summary>The identifier of the block a chunk is promoted to.</summary>
    internal static string BuildChunkBlockId(ReaderChunk chunk, int index) =>
        !string.IsNullOrWhiteSpace(chunk.Id) ? chunk.Id : "chunk-" + index.ToString("D4", CultureInfo.InvariantCulture);

    private static IEnumerable<OfficeDocumentBlock> BuildChunkDocumentBlocks(IReadOnlyList<ReaderChunk> chunks) {
        for (int i = 0; i < chunks.Count; i++) {
            ReaderChunk chunk = chunks[i];
            string blockId = BuildChunkBlockId(chunk, i);
            yield return new OfficeDocumentBlock {
                ChunkProjection = chunk,
                Id = blockId,
                Kind = string.IsNullOrWhiteSpace(chunk.Location.SourceBlockKind) ? "chunk" : chunk.Location.SourceBlockKind!,
                Text = chunk.Text ?? string.Empty,
                Location = chunk.Location
            };
        }
    }

    private static IReadOnlyList<OfficeDocumentPage> BuildChunkDocumentPages(
        IReadOnlyList<ReaderChunk> chunks,
        IReadOnlyList<OfficeDocumentBlock> blocks,
        IReadOnlyList<ReaderTable> tables,
        IReadOnlyList<OfficeDocumentAsset> assets,
        IReadOnlyList<OfficeDocumentOcrCandidate> ocrCandidates) {
        if (chunks.Count == 0 && tables.Count == 0 && assets.Count == 0 && ocrCandidates.Count == 0) {
            return Array.Empty<OfficeDocumentPage>();
        }

        var pages = new List<OfficeDocumentPage>();
        var chunksByPage = chunks.ToLookup(chunk => chunk.Location.PageNumber);
        var blocksByPage = blocks.ToLookup(block => block.Location.PageNumber);
        var tablesByPage = tables.ToLookup(table => table.Location?.PageNumber);
        var assetsByPage = assets.ToLookup(asset => asset.Location.PageNumber);
        var ocrCandidatesByPage = ocrCandidates.ToLookup(candidate => candidate.Location.PageNumber);

        var pageNumbers = chunks
            .Where(static chunk => chunk.Location.PageNumber.HasValue)
            .Select(static chunk => chunk.Location.PageNumber!.Value)
            .Concat(tables.Where(static table => table.Location?.PageNumber != null).Select(static table => table.Location!.PageNumber!.Value))
            .Concat(assets.Where(static asset => asset.Location.PageNumber.HasValue).Select(static asset => asset.Location.PageNumber!.Value))
            .Concat(ocrCandidates.Where(static candidate => candidate.Location.PageNumber.HasValue).Select(static candidate => candidate.Location.PageNumber!.Value))
            .Distinct()
            .OrderBy(static page => page);
        foreach (int pageNumber in pageNumbers) {
            ReaderLocation location = chunksByPage[pageNumber].FirstOrDefault()?.Location
                ?? tablesByPage[pageNumber].FirstOrDefault()?.Location
                ?? assetsByPage[pageNumber].FirstOrDefault()?.Location
                ?? ocrCandidatesByPage[pageNumber].First().Location;
            pages.Add(BuildChunkPage(
                number: pageNumber,
                name: null,
                location: BuildContainerLocation(location, "page"),
                blocks: blocksByPage[pageNumber].ToArray(),
                tables: tablesByPage[pageNumber].ToArray(),
                assets: assetsByPage[pageNumber].ToArray(),
                ocrCandidates: ocrCandidatesByPage[pageNumber].ToArray()));
        }

        var chunksBySlide = chunks.ToLookup(chunk => chunk.Location.Slide);
        var blocksBySlide = blocks.ToLookup(block => block.Location.Slide);
        var tablesBySlide = tables.ToLookup(table => table.Location?.Slide);
        var assetsBySlide = assets.ToLookup(asset => asset.Location.Slide);
        var ocrCandidatesBySlide = ocrCandidates.ToLookup(candidate => candidate.Location.Slide);

        var slideNumbers = chunks
            .Where(static chunk => chunk.Location.Slide.HasValue)
            .Select(static chunk => chunk.Location.Slide!.Value)
            .Concat(tables.Where(static table => table.Location?.Slide != null).Select(static table => table.Location!.Slide!.Value))
            .Concat(assets.Where(static asset => asset.Location.Slide.HasValue).Select(static asset => asset.Location.Slide!.Value))
            .Concat(ocrCandidates.Where(static candidate => candidate.Location.Slide.HasValue).Select(static candidate => candidate.Location.Slide!.Value))
            .Distinct()
            .OrderBy(static slide => slide);
        foreach (int slideNumber in slideNumbers) {
            ReaderLocation location = chunksBySlide[slideNumber].FirstOrDefault()?.Location
                ?? tablesBySlide[slideNumber].FirstOrDefault()?.Location
                ?? assetsBySlide[slideNumber].FirstOrDefault()?.Location
                ?? ocrCandidatesBySlide[slideNumber].First().Location;
            pages.Add(BuildChunkPage(
                number: slideNumber,
                name: null,
                location: BuildContainerLocation(location, "slide"),
                blocks: blocksBySlide[slideNumber].ToArray(),
                tables: tablesBySlide[slideNumber].ToArray(),
                assets: assetsBySlide[slideNumber].ToArray(),
                ocrCandidates: ocrCandidatesBySlide[slideNumber].ToArray()));
        }

        var chunksBySheet = chunks.ToLookup(chunk => chunk.Location.Sheet);
        var blocksBySheet = blocks.ToLookup(block => block.Location.Sheet);
        var tablesBySheet = tables.ToLookup(table => table.Location?.Sheet);
        var assetsBySheet = assets.ToLookup(asset => asset.Location.Sheet);
        var ocrCandidatesBySheet = ocrCandidates.ToLookup(candidate => candidate.Location.Sheet);

        var sheetNames = chunks
            .Where(static chunk => !string.IsNullOrWhiteSpace(chunk.Location.Sheet))
            .Select(static chunk => chunk.Location.Sheet!)
            .Concat(tables.Where(static table => !string.IsNullOrWhiteSpace(table.Location?.Sheet)).Select(static table => table.Location!.Sheet!))
            .Concat(assets.Where(static asset => !string.IsNullOrWhiteSpace(asset.Location.Sheet)).Select(static asset => asset.Location.Sheet!))
            .Concat(ocrCandidates.Where(static candidate => !string.IsNullOrWhiteSpace(candidate.Location.Sheet)).Select(static candidate => candidate.Location.Sheet!))
            .Distinct(StringComparer.Ordinal);
        foreach (string sheetName in sheetNames) {
            ReaderLocation location = chunksBySheet[sheetName].FirstOrDefault()?.Location
                ?? tablesBySheet[sheetName].FirstOrDefault()?.Location
                ?? assetsBySheet[sheetName].FirstOrDefault()?.Location
                ?? ocrCandidatesBySheet[sheetName].First().Location;
            pages.Add(BuildChunkPage(
                number: null,
                name: sheetName,
                location: BuildContainerLocation(location, "sheet"),
                blocks: blocksBySheet[sheetName].ToArray(),
                tables: tablesBySheet[sheetName].ToArray(),
                assets: assetsBySheet[sheetName].ToArray(),
                ocrCandidates: ocrCandidatesBySheet[sheetName].ToArray()));
        }

        return pages.Count == 0 ? Array.Empty<OfficeDocumentPage>() : pages;
    }

    private static OfficeDocumentPage BuildChunkPage(int? number, string? name, ReaderLocation location, IReadOnlyList<OfficeDocumentBlock> blocks, IReadOnlyList<ReaderTable> tables, IReadOnlyList<OfficeDocumentAsset> assets, IReadOnlyList<OfficeDocumentOcrCandidate> ocrCandidates) {
        return new OfficeDocumentPage {
            Number = number,
            Name = name,
            Location = location,
            Blocks = blocks,
            Tables = tables,
            Assets = assets,
            Links = Array.Empty<OfficeDocumentLink>(),
            Forms = Array.Empty<OfficeDocumentFormField>(),
            OcrCandidates = ocrCandidates
        };
    }

    private static ReaderLocation BuildContainerLocation(ReaderLocation source, string containerKind) {
        return new ReaderLocation {
            Path = source.Path,
            Sheet = source.Sheet,
            Slide = source.Slide,
            PageNumber = source.PageNumber,
            SourceBlockKind = containerKind,
            BlockAnchor = containerKind + "-" + (source.PageNumber?.ToString(CultureInfo.InvariantCulture) ?? source.Slide?.ToString(CultureInfo.InvariantCulture) ?? source.Sheet ?? "0")
        };
    }

    private static IEnumerable<OfficeDocumentOcrCandidate> BuildChunkDocumentOcrCandidates(IReadOnlyList<OfficeDocumentBlock> blocks, IReadOnlyList<OfficeDocumentAsset> assets) {
        Dictionary<(char Kind, int Number, string? Name, int? Selection), int>? textBlockCounts = null;
        for (int i = 0; i < assets.Count; i++) {
            OfficeDocumentAsset asset = assets[i];
            if (!string.Equals(asset.Kind, "image", StringComparison.OrdinalIgnoreCase)) {
                continue;
            }

            textBlockCounts ??= CountSubstantiveTextBlocks(blocks);
            var container = ReaderContainers.GetKey(asset.Location);
            // A file without pages, slides or sheets counts all of its blocks.
            textBlockCounts.TryGetValue(container.Kind == 'f' ? default : container, out int textBlockCount);
            string reason = textBlockCount == 0
                ? "Image asset has no substantive native text in the same document container."
                : "Image asset may contain text that native extraction cannot inspect.";

            yield return new OfficeDocumentOcrCandidate {
                Id = asset.Id + "-ocr",
                Kind = "image",
                Reason = reason,
                Confidence = textBlockCount == 0 ? 0.75D : 0.35D,
                AssetId = asset.Id,
                ImageCount = 1,
                TextBlockCount = textBlockCount,
                Location = asset.Location
            };
        }
    }

    /// <summary>Counts the blocks with text of their own in each page, slide and sheet, and in the whole document under the default key.</summary>
    private static Dictionary<(char Kind, int Number, string? Name, int? Selection), int> CountSubstantiveTextBlocks(IReadOnlyList<OfficeDocumentBlock> blocks) {
        var counts = ReaderContainers.Group(blocks.Where(static block => HasSubstantiveNativeText(block.Text)), static block => block.Location)
            .ToDictionary(static group => group.Key, static group => group.Count());
        counts[default] = counts.Values.Sum();
        return counts;
    }

    private static bool HasSubstantiveNativeText(string? text) {
        if (string.IsNullOrWhiteSpace(text)) {
            return false;
        }

        string value = text!.Trim();
        if (value.StartsWith("![", StringComparison.Ordinal)) {
            return false;
        }

        if (string.Equals(value, "Picture", StringComparison.OrdinalIgnoreCase) ||
            value.StartsWith("Picture ", StringComparison.OrdinalIgnoreCase)) {
            return false;
        }

        return true;
    }

    private static IReadOnlyList<OfficeDocumentDiagnostic> BuildChunkDocumentDiagnostics(
        IReadOnlyList<ReaderChunk> chunks,
        IReadOnlyList<OfficeDocumentOcrCandidate> ocrCandidates,
        ReaderDetectionResult? detection) {
        var diagnostics = new List<OfficeDocumentDiagnostic>();
        AddDetectionDiagnostic(diagnostics, detection);
        for (int i = 0; i < chunks.Count; i++) {
            ReaderChunk chunk = chunks[i];
            if (chunk.Warnings == null) {
                continue;
            }

            for (int warningIndex = 0; warningIndex < chunk.Warnings.Count; warningIndex++) {
                diagnostics.Add(BuildWarningDiagnostic(chunk.Warnings[warningIndex], chunk.Location));
            }
        }

        for (int i = 0; i < ocrCandidates.Count; i++) {
            OfficeDocumentOcrCandidate candidate = ocrCandidates[i];
            diagnostics.Add(new OfficeDocumentDiagnostic {
                Severity = OfficeDiagnosticSeverity.Warning,
                Category = OfficeDocumentDiagnosticCategory.Ocr,
                Code = "ocr-needed",
                Message = candidate.Reason ?? "OCR may be needed before text extraction is complete.",
                Source = "officeimo.reader",
                IsRecoverable = true,
                Location = candidate.Location
            });
        }

        return diagnostics.Count == 0 ? Array.Empty<OfficeDocumentDiagnostic>() : diagnostics;
    }

    // Archive warning chunks describe skipped content, including limits with no general Reader diagnostic code.
    internal const string ArchiveOmissionKind = "archive-omission";

    internal static OfficeDocumentDiagnostic BuildWarningDiagnostic(string warning, ReaderLocation location) {
        string message = warning ?? string.Empty;
        string lower = message.ToLowerInvariant();
        string code = "reader-warning";
        OfficeDocumentDiagnosticCategory category = OfficeDocumentDiagnosticCategory.Adapter;

        if (lower.Contains("maxinputbytes") || lower.Contains("maxtotalbytes")) {
            code = "input-limit-exceeded";
            category = OfficeDocumentDiagnosticCategory.Limit;
        } else if (lower.Contains("maxreturnedchunks")) {
            code = "output-limit-reached";
            category = OfficeDocumentDiagnosticCategory.Limit;
        } else if (lower.Contains("parse error") || lower.Contains("malformed")) {
            code = "parse-failed";
            category = OfficeDocumentDiagnosticCategory.Parsing;
        } else if (lower.Contains("unsupported")) {
            code = "unsupported-content";
            category = OfficeDocumentDiagnosticCategory.Content;
        } else if (lower.Contains("truncat")) {
            code = "content-truncated";
            category = OfficeDocumentDiagnosticCategory.Content;
        } else if (IsLosslessSplit(lower)) {
            // Every character is in one of the parts, so nothing is missing from the result.
            code = "content-split";
        } else if (lower.Contains("read error") || lower.Contains("i/o") || lower.Contains("could not be read")) {
            code = "read-failed";
            category = OfficeDocumentDiagnosticCategory.Input;
        } else if (location.SourceBlockKind == ArchiveOmissionKind) {
            code = "archive-content-omitted";
            category = OfficeDocumentDiagnosticCategory.Content;
        }

        return new OfficeDocumentDiagnostic {
            Severity = OfficeDiagnosticSeverity.Warning,
            Category = category,
            Code = code,
            Message = message,
            Source = "officeimo.reader",
            IsRecoverable = true,
            Location = location
        };
    }

    private static bool IsLosslessSplit(string lowerCaseWarning) =>
        lowerCaseWarning.Contains("split due to maxchars") || lowerCaseWarning.Contains("split due to readeroptions.maxchars")
        || lowerCaseWarning.Contains("split at readeroptions.maxchars");

    private static void AddDetectionDiagnostic(
        List<OfficeDocumentDiagnostic> diagnostics,
        ReaderDetectionResult? detection) {
        if (detection == null || !detection.ContentInspected) return;

        if (detection.IsMismatch) {
            diagnostics.Add(new OfficeDocumentDiagnostic {
                Severity = OfficeDiagnosticSeverity.Warning,
                Category = OfficeDocumentDiagnosticCategory.Detection,
                Code = "input-kind-mismatch",
                Message = $"Content was detected as {(detection.ContentKind == ReaderInputKind.Unknown ? detection.MediaType : detection.ContentKind.ToString())} but the source extension indicates {detection.ExtensionKind}.",
                Source = "officeimo.reader.detection",
                IsRecoverable = true,
                Location = new ReaderLocation { Path = detection.SourceName },
                Attributes = BuildDetectionAttributes(detection)
            });
        } else if (detection.ExtensionKind == ReaderInputKind.Unknown &&
            (detection.ContentKind != ReaderInputKind.Unknown || detection.ContentExtension != null)) {
            diagnostics.Add(new OfficeDocumentDiagnostic {
                Severity = OfficeDiagnosticSeverity.Information,
                Category = OfficeDocumentDiagnosticCategory.Detection,
                Code = "input-kind-detected",
                Message = detection.ContentKind == ReaderInputKind.Unknown
                    ? $"Input format {detection.MediaType} was selected from content evidence."
                    : $"Input kind {detection.ContentKind} was selected from content evidence.",
                Source = "officeimo.reader.detection",
                IsRecoverable = true,
                Location = new ReaderLocation { Path = detection.SourceName },
                Attributes = BuildDetectionAttributes(detection)
            });
        }
    }

    private static IReadOnlyDictionary<string, string> BuildDetectionAttributes(ReaderDetectionResult detection) {
        return new Dictionary<string, string>(StringComparer.Ordinal) {
            ["extensionKind"] = detection.ExtensionKind.ToString(),
            ["contentKind"] = detection.ContentKind.ToString(),
            ["effectiveKind"] = detection.Kind.ToString(),
            ["contentConfidence"] = detection.ContentConfidence.ToString(),
            ["mediaType"] = detection.MediaType ?? string.Empty,
            ["evidence"] = string.Join(",", detection.Evidence)
        };
    }

    private static OfficeDocumentReadResult ApplyDetectionDiagnostics(
        OfficeDocumentReadResult result,
        ReaderDetectionResult detection) {
        var diagnostics = new List<OfficeDocumentDiagnostic>(result.Diagnostics ?? Array.Empty<OfficeDocumentDiagnostic>());
        AddDetectionDiagnostic(diagnostics, detection);
        result.Diagnostics = diagnostics.Count == 0 ? Array.Empty<OfficeDocumentDiagnostic>() : diagnostics.ToArray();
        return result;
    }

    // A file name can end in a space, so the path of an opened file stays as it is.
    internal static string NormalizeLogicalSourceName(string? sourceName, string fallback, string? localPath = null) {
        if (localPath != null && localPath == sourceName) return localPath;
        if (!string.IsNullOrWhiteSpace(sourceName)) {
            return sourceName!.Trim();
        }

        return fallback;
    }
}
