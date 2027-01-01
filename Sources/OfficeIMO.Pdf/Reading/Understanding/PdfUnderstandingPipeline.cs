namespace OfficeIMO.Pdf;

/// <summary>Configures independently replaceable PDF understanding stages.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfUnderstandingPipelineOptions {
    /// <summary>Default maximum selected pages processed by one semantic read.</summary>
    public static int DefaultMaxPages => 10_000;

    /// <summary>Creates the built-in structured semantic profile.</summary>
    public static PdfUnderstandingPipelineOptions Structured() => new PdfUnderstandingPipelineOptions {
        GlyphDecoding = PdfAdvancedUnderstandingStages.GlyphDecoding,
        WordGrouping = PdfAdvancedUnderstandingStages.WordGrouping,
        LineGrouping = PdfAdvancedUnderstandingStages.LineGrouping,
        TableDetection = PdfAdvancedUnderstandingStages.TableDetection,
        PageSegmentation = PdfAdvancedUnderstandingStages.PageSegmentation,
        ReadingOrder = PdfAdvancedUnderstandingStages.ReadingOrder,
        SemanticClassification = PdfAdvancedUnderstandingStages.SemanticClassification,
        ImageRegionDetection = PdfAdvancedUnderstandingStages.ImageRegionDetection
    };

    /// <summary>Glyph/text decoding stage.</summary>
    public IPdfGlyphDecodingStage? GlyphDecoding { get; set; }
    /// <summary>Word grouping stage.</summary>
    public IPdfWordGroupingStage? WordGrouping { get; set; }
    /// <summary>Line grouping stage.</summary>
    public IPdfLineGroupingStage? LineGrouping { get; set; }
    /// <summary>Table detection stage run before general page segmentation.</summary>
    public IPdfTableDetectionStage? TableDetection { get; set; }
    /// <summary>Page segmentation stage.</summary>
    public IPdfPageSegmentationStage? PageSegmentation { get; set; }
    /// <summary>Reading-order stage.</summary>
    public IPdfReadingOrderStage? ReadingOrder { get; set; }
    /// <summary>Semantic classification stage.</summary>
    public IPdfSemanticClassificationStage? SemanticClassification { get; set; }
    /// <summary>Image-region and figure-caption association stage.</summary>
    public IPdfImageRegionDetectionStage? ImageRegionDetection { get; set; }
    /// <summary>Maximum selected pages processed by one run.</summary>
    public int MaxPages { get; set; } = DefaultMaxPages;
    /// <summary>Maximum decoded text runs retained for one page.</summary>
    public int MaxRunsPerPage { get; set; } = 100_000;
    /// <summary>Maximum decoded text characters retained for one page.</summary>
    public int MaxTextCharactersPerPage { get; set; } = 4 * 1024 * 1024;
    /// <summary>Maximum grouped words retained for one page.</summary>
    public int MaxWordsPerPage { get; set; } = 100_000;
    /// <summary>Maximum grouped lines retained for one page.</summary>
    public int MaxLinesPerPage { get; set; } = 50_000;
    /// <summary>Maximum table candidates retained for one page.</summary>
    public int MaxTableCandidatesPerPage { get; set; } = 1_024;
    /// <summary>
    /// Treat a table's first row as its header when every cell in it is text and a column below it holds numbers or
    /// dates. Used only when the PDF has no tagged header row and no distinct header styling. True by default.
    /// </summary>
    public bool InferTableHeaderFromColumnTypes { get; set; } = true;
    /// <summary>Maximum regions and semantic elements retained for one page.</summary>
    public int MaxRegionsPerPage { get; set; } = 10_000;
    internal const int DefaultMaxImageRegionsPerPage = 10_000;
    /// <summary>Maximum positioned image regions retained for one page.</summary>
    public int MaxImageRegionsPerPage { get; set; } = DefaultMaxImageRegionsPerPage;
    /// <summary>Maximum viable image-caption association edges retained before deterministic matching.</summary>
    public int MaxImageCaptionCandidatesPerPage { get; set; } = 100_000;
    internal const long DefaultMaxWorkUnitsPerPage = 10_000_000;
    /// <summary>
    /// Maximum comparison and traversal work performed by built-in stages for one page. Reading painted table borders is counted
    /// apart, up to the same value: a page that needs more keeps the tables read from its text instead of failing.
    /// </summary>
    public long MaxWorkUnitsPerPage { get; set; } = DefaultMaxWorkUnitsPerPage;
    /// <summary>Maximum comparison and traversal work performed by document-wide semantic enrichment.</summary>
    public long MaxDocumentWorkUnits { get; set; } = 10_000_000;

    internal static PdfUnderstandingPipelineOptions Resolve(PdfUnderstandingPipelineOptions? overrides) {
        PdfUnderstandingPipelineOptions source = overrides ?? new PdfUnderstandingPipelineOptions();
        return new PdfUnderstandingPipelineOptions {
            GlyphDecoding = source.GlyphDecoding ?? PdfAdvancedUnderstandingStages.GlyphDecoding,
            WordGrouping = source.WordGrouping ?? PdfAdvancedUnderstandingStages.WordGrouping,
            LineGrouping = source.LineGrouping ?? PdfAdvancedUnderstandingStages.LineGrouping,
            TableDetection = source.TableDetection ?? PdfAdvancedUnderstandingStages.TableDetection,
            PageSegmentation = source.PageSegmentation ?? PdfAdvancedUnderstandingStages.PageSegmentation,
            ReadingOrder = source.ReadingOrder ?? PdfAdvancedUnderstandingStages.ReadingOrder,
            SemanticClassification = source.SemanticClassification ?? PdfAdvancedUnderstandingStages.SemanticClassification,
            ImageRegionDetection = source.ImageRegionDetection ?? PdfAdvancedUnderstandingStages.ImageRegionDetection,
            MaxPages = source.MaxPages,
            MaxRunsPerPage = source.MaxRunsPerPage,
            MaxTextCharactersPerPage = source.MaxTextCharactersPerPage,
            MaxWordsPerPage = source.MaxWordsPerPage,
            MaxLinesPerPage = source.MaxLinesPerPage,
            MaxTableCandidatesPerPage = source.MaxTableCandidatesPerPage,
            InferTableHeaderFromColumnTypes = source.InferTableHeaderFromColumnTypes,
            MaxRegionsPerPage = source.MaxRegionsPerPage,
            MaxImageRegionsPerPage = source.MaxImageRegionsPerPage,
            MaxImageCaptionCandidatesPerPage = source.MaxImageCaptionCandidatesPerPage,
            MaxWorkUnitsPerPage = source.MaxWorkUnitsPerPage,
            MaxDocumentWorkUnits = source.MaxDocumentWorkUnits
        };
    }
}

/// <summary>Runs a bounded, typed, pluggable PDF text-understanding pipeline.</summary>
internal sealed partial class PdfUnderstandingPipeline {
    private readonly IPdfGlyphDecodingStage _glyphDecoding;
    private readonly IPdfWordGroupingStage _wordGrouping;
    private readonly IPdfLineGroupingStage _lineGrouping;
    private readonly IPdfTableDetectionStage _tableDetection;
    private readonly IPdfPageSegmentationStage _pageSegmentation;
    private readonly IPdfReadingOrderStage _readingOrder;
    private readonly IPdfSemanticClassificationStage _semanticClassification;
    private readonly IPdfImageRegionDetectionStage _imageRegionDetection;
    private readonly PdfTextLayoutOptions _layout;
    private readonly int _maxPages;
    private readonly PdfUnderstandingPipelineOptions _limits;
    private readonly bool _restrictLogicalProjectionToReadingOrder;
    private readonly bool _includeImages;
    private readonly bool _collectImagePlacements;

    /// <summary>Creates a pipeline by overlaying caller stages on the canonical structured stage set.</summary>
    internal PdfUnderstandingPipeline(PdfTextLayoutOptions layout, PdfUnderstandingPipelineOptions? options = null,
        bool includeImages = true, bool collectImagePlacements = false) {
        PdfUnderstandingPipelineOptions effective = PdfUnderstandingPipelineOptions.Resolve(options);
        _glyphDecoding = effective.GlyphDecoding!;
        _wordGrouping = effective.WordGrouping!;
        _lineGrouping = effective.LineGrouping!;
        _tableDetection = effective.TableDetection!;
        _pageSegmentation = effective.PageSegmentation!;
        _readingOrder = effective.ReadingOrder!;
        _semanticClassification = effective.SemanticClassification!;
        _imageRegionDetection = effective.ImageRegionDetection!;
        _restrictLogicalProjectionToReadingOrder =
            !ReferenceEquals(_wordGrouping, PdfAdvancedUnderstandingStages.WordGrouping) ||
            !ReferenceEquals(_lineGrouping, PdfAdvancedUnderstandingStages.LineGrouping) ||
            !ReferenceEquals(_tableDetection, PdfAdvancedUnderstandingStages.TableDetection) ||
            !ReferenceEquals(_pageSegmentation, PdfAdvancedUnderstandingStages.PageSegmentation) ||
            !ReferenceEquals(_readingOrder, PdfAdvancedUnderstandingStages.ReadingOrder);
        _layout = layout ?? throw new ArgumentNullException(nameof(layout));
        _maxPages = effective.MaxPages;
        _limits = effective;
        _includeImages = includeImages;
        _collectImagePlacements = collectImagePlacements;
        if (_maxPages <= 0) throw new ArgumentOutOfRangeException(nameof(options), effective.MaxPages, "Maximum pages must be positive.");
        ValidateLimit(effective.MaxRunsPerPage, nameof(effective.MaxRunsPerPage));
        ValidateLimit(effective.MaxTextCharactersPerPage, nameof(effective.MaxTextCharactersPerPage));
        ValidateLimit(effective.MaxWordsPerPage, nameof(effective.MaxWordsPerPage));
        ValidateLimit(effective.MaxLinesPerPage, nameof(effective.MaxLinesPerPage));
        ValidateLimit(effective.MaxTableCandidatesPerPage, nameof(effective.MaxTableCandidatesPerPage));
        ValidateLimit(effective.MaxRegionsPerPage, nameof(effective.MaxRegionsPerPage));
        ValidateLimit(effective.MaxImageRegionsPerPage, nameof(effective.MaxImageRegionsPerPage));
        ValidateLimit(effective.MaxImageCaptionCandidatesPerPage, nameof(effective.MaxImageCaptionCandidatesPerPage));
        ValidateLimit(effective.MaxWorkUnitsPerPage, nameof(effective.MaxWorkUnitsPerPage));
        ValidateLimit(effective.MaxDocumentWorkUnits, nameof(effective.MaxDocumentWorkUnits));
    }

    internal IReadOnlyList<PdfUnderstandingPageResult> RunPages(
        PdfReadDocument document,
        int[] pageNumbers,
        CancellationToken cancellationToken = default) =>
        RunPages(document, pageNumbers, skipPaintedBorders: null, sharePageOperations: false, maxDegreeOfParallelism: null, cancellationToken);

    internal IReadOnlyList<PdfUnderstandingPageResult> RunPages(
        PdfReadDocument document,
        int[] pageNumbers,
        ISet<int>? skipPaintedBorders,
        bool sharePageOperations,
        int? maxDegreeOfParallelism,
        CancellationToken cancellationToken) {
        Guard.NotNull(document, nameof(document));
        Guard.NotNull(pageNumbers, nameof(pageNumbers));
        if (pageNumbers.Length > _maxPages) throw PdfReadLimit.ExceededOption(nameof(PdfUnderstandingPipelineOptions), nameof(PdfUnderstandingPipelineOptions.MaxPages), _maxPages, pageNumbers.Length);
        // The built-in stages keep no state between pages. A caller's stage sees one page at a time, in the selected order.
        int degree = UsesOnlyBuiltInStages && pageNumbers.Distinct().Count() == pageNumbers.Length
            ? PdfPageParallelReader.ResolveDegree(maxDegreeOfParallelism ?? document.ReadOptions.MaxDegreeOfParallelism, pageNumbers.Length)
            : 1;
        // Equal data is stored once across the pages of a longer read. A caller's stage may keep what it returned, so
        // only pages of the built-in stages take part. Each worker borrows its own tables, which end with this read.
        var sharedData = pageNumbers.Length >= MinimumPagesForSharedData && UsesOnlyBuiltInStages
            ? new System.Collections.Concurrent.ConcurrentBag<PdfTextSpan.SharedData>() : null;
        return Array.AsReadOnly(PdfPageParallelReader.Read(
            pageNumbers.Length,
            degree,
            (index, token) => {
                PdfUnderstandingPageResult page = RunPage(document.Pages[pageNumbers[index] - 1], pageNumbers[index],
                    skipPaintedBorders?.Contains(pageNumbers[index]) == true, sharePageOperations, token);
                if (sharedData is not null) {
                    if (!sharedData.TryTake(out PdfTextSpan.SharedData? tables)) tables = new PdfTextSpan.SharedData();
                    tables.Apply(page, token);
                    sharedData.Add(tables);
                }
                return page;
            },
            cancellationToken));
    }

    // Shorter documents keep too little for the tables to pay.
    private const int MinimumPagesForSharedData = 16;

    private bool UsesOnlyBuiltInStages =>
        !_restrictLogicalProjectionToReadingOrder &&
        ReferenceEquals(_glyphDecoding, PdfAdvancedUnderstandingStages.GlyphDecoding) &&
        ReferenceEquals(_semanticClassification, PdfAdvancedUnderstandingStages.SemanticClassification) &&
        ReferenceEquals(_imageRegionDetection, PdfAdvancedUnderstandingStages.ImageRegionDetection);

    internal PdfUnderstandingPageResult RunPositionedPage(
        PdfReadPage page,
        int pageNumber,
        IReadOnlyList<PdfTextSpan> runs,
        IReadOnlyList<PdfUnderstandingWord> words,
        IReadOnlyList<PdfUnderstandingLine> lines,
        Type sourceProviderType,
        CancellationToken cancellationToken,
        long priorWorkUnits = 0, bool reconstructOcrLayout = false,
        IReadOnlyList<PdfFontInspectionDiagnostic>? textDecodingDiagnostics = null, int skippedBodyLetters = 0) {
        Guard.NotNull(page, nameof(page));
        Guard.NotNull(runs, nameof(runs));
        Guard.NotNull(words, nameof(words));
        Guard.NotNull(lines, nameof(lines));
        Guard.NotNull(sourceProviderType, nameof(sourceProviderType));
#pragma warning disable CA1512 // ThrowIfNegativeOrZero is unavailable on every target framework.
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(pageNumber);
#pragma warning restore CA1512
        var context = CreateContext(page, pageNumber, cancellationToken);
        context.TextDecodingDiagnostics = textDecodingDiagnostics ?? Array.Empty<PdfFontInspectionDiagnostic>();
        if (priorWorkUnits > 0) context.ConsumeWork(priorWorkUnits);
        EnsureCount(runs.Count, _limits.MaxRunsPerPage, nameof(_limits.MaxRunsPerPage));
        EnsureTextCharacters(runs.Select(static run => run.Text), _limits.MaxTextCharactersPerPage, nameof(_limits.MaxTextCharactersPerPage));
        EnsureCount(words.Count, _limits.MaxWordsPerPage, nameof(_limits.MaxWordsPerPage));
        EnsureTextCharacters(words.Select(static word => word.Text), _limits.MaxTextCharactersPerPage, nameof(_limits.MaxTextCharactersPerPage));
        EnsureCount(lines.Count, _limits.MaxLinesPerPage, nameof(_limits.MaxLinesPerPage));
        if (reconstructOcrLayout) {
            if (!_restrictLogicalProjectionToReadingOrder &&
                ReferenceEquals(_semanticClassification, PdfAdvancedUnderstandingStages.SemanticClassification) &&
                ReferenceEquals(_imageRegionDetection, PdfAdvancedUnderstandingStages.ImageRegionDetection)) {
                PdfUnderstandingReadingFrame frame = PdfUnderstandingReadingFrame.CreateForPositionedWords(context, words);
                runs = frame.ProjectRuns(runs);
                words = frame.ProjectWords(words);
                lines = frame.ProjectLines(lines);
                context.SetReadingFrame(frame);
            }
            context.DecodedRuns = runs;
            PdfUnderstandingWord[] ocrWords = lines.Where(static line => line.SourceKind == PdfLogicalContentSourceKind.Ocr)
                .SelectMany(static line => line.Words).Distinct().ToArray();
            context.ConsumeWork(words.Count);
            IReadOnlyList<PdfUnderstandingLine> rebuilt = NotNull(_lineGrouping.GroupLines(context, ocrWords), nameof(IPdfLineGroupingStage));
            EnsureCount(rebuilt.Count, _limits.MaxLinesPerPage, nameof(_limits.MaxLinesPerPage));
            var combined = lines.Where(static line => line.SourceKind != PdfLogicalContentSourceKind.Ocr).ToList();
            foreach (PdfUnderstandingLine line in rebuilt) {
                context.ConsumeWork();
                PdfLogicalVisualBounds? visual = line.Words.All(static word => word.VisualBounds is not null)
                    ? new PdfLogicalVisualBounds(line.Words.Min(static word => word.VisualBounds!.Left),
                        line.Words.Min(static word => word.VisualBounds!.Top), line.Words.Max(static word => word.VisualBounds!.Right),
                        line.Words.Max(static word => word.VisualBounds!.Bottom)) : null;
                combined.Add(new PdfUnderstandingLine(line.Words, line.Text, line.Confidence,
                    line.Evidence.Concat(new[] { new PdfInferenceEvidence("line-ocr-reconstructed-layout",
                        "OCR line hierarchy was reconstructed from accepted word geometry.", 0.75D) }),
                    PdfLogicalContentSourceKind.Ocr, visualBounds: visual));
            }
            EnsureCount(combined.Count, _limits.MaxLinesPerPage, nameof(_limits.MaxLinesPerPage));
            lines = combined.AsReadOnly();
        }
        context.DecodedRuns = runs;
        var trace = new List<PdfUnderstandingStageTrace>(8) {
            new PdfUnderstandingStageTrace("positioned-word-input", sourceProviderType, runs.Count, words.Count) { SkippedBodyLetters = skippedBodyLetters },
            new PdfUnderstandingStageTrace("positioned-line-input", sourceProviderType, words.Count, lines.Count)
        };
        IReadOnlyList<PdfUnderstandingTableCandidate> tableCandidates = NotNull(
            _tableDetection.DetectTables(context, lines),
            nameof(IPdfTableDetectionStage));
        return RunFromLines(context, runs, words, lines, tableCandidates, _tableDetection.GetType(), trace, cancellationToken);
    }

    // A positioned provider can establish order in a corrected image frame before projecting its
    // geometry back to the source page. Reuse the canonical table, segmentation, and XY-cut owners.
    // Custom stages still run exactly once, on the actual source-page geometry in RunPositionedPage.
    internal IReadOnlyList<PdfUnderstandingLine> InferPositionedReadingOrder(
        PdfReadPage page, int pageNumber, IReadOnlyList<PdfUnderstandingWord> words,
        IReadOnlyList<PdfUnderstandingLine> lines, double visualWidth, double visualHeight,
        CancellationToken token, out long workUnits) {
        EnsureCount(words.Count, _limits.MaxWordsPerPage, nameof(_limits.MaxWordsPerPage));
        EnsureCount(lines.Count, _limits.MaxLinesPerPage, nameof(_limits.MaxLinesPerPage));
        EnsureTextCharacters(words.Select(static word => word.Text), _limits.MaxTextCharactersPerPage, nameof(_limits.MaxTextCharactersPerPage));
        var context = new PdfUnderstandingPageContext(page, pageNumber, _layout,
            _limits.MaxTextCharactersPerPage, _limits.MaxWordsPerPage, _limits.MaxWorkUnitsPerPage, token) {
            MaxTableCandidatesPerPage = _limits.MaxTableCandidatesPerPage,
            InferTableHeaderFromColumnTypes = _limits.InferTableHeaderFromColumnTypes
        };
        try {
            IReadOnlyList<PdfUnderstandingTableCandidate> tables = PdfAdvancedUnderstandingStages.TableDetection.DetectTables(context, lines);
            EnsureCount(tables.Count, _limits.MaxTableCandidatesPerPage, nameof(_limits.MaxTableCandidatesPerPage));
            EnsureTableCandidateArtifacts(context, tables, _limits.MaxLinesPerPage, _limits.MaxWordsPerPage, _limits.MaxTextCharactersPerPage);
            context.TableCandidates = tables;
            IReadOnlyList<PdfUnderstandingRegion> regions = PdfAdvancedUnderstandingStages.PageSegmentation.Segment(context, lines);
            EnsureCount(regions.Count, _limits.MaxRegionsPerPage, nameof(_limits.MaxRegionsPerPage));
            IReadOnlyList<PdfUnderstandingRegion> ordered = PdfRecursiveXyCutReadingOrderStage
                .OrderInVisualFrame(context, regions, visualWidth, visualHeight);
            workUnits = context.WorkUnitsConsumed;
            return ordered.SelectMany(static region => region.Lines).ToArray();
        } finally {
            context.CompleteOperation();
        }
    }

    private PdfUnderstandingPageResult RunPage(PdfReadPage page, int pageNumber,
        bool skipPaintedBorders, bool sharePageOperations, CancellationToken cancellationToken) {
        using PdfReadPage.DecodedContentReuseScope contentReuse = page.ReuseDecodedContent(sharePageOperations);
        PdfUnderstandingPageContext context = CreateContext(page, pageNumber, cancellationToken);
        context.SkipPaintedBorders = skipPaintedBorders;
        PdfUnderstandingPageResult result = RunPage(context, cancellationToken);
        page.PrepareOptionalContentUsage(cancellationToken);
        return result;
    }

    internal PdfUnderstandingPageResult RunInspectionPage(PdfReadPage page, int pageNumber, bool recoverDecodableText,
        CancellationToken cancellationToken, out PdfUnsupportedTextMappingException? mappingFailure) {
        using PdfReadPage.DecodedContentReuseScope contentReuse = page.ReuseDecodedContent();
        PdfUnderstandingPageContext context = CreateContext(page, pageNumber, cancellationToken);
        if (recoverDecodableText) context.InspectionTextRecovery = new PdfTextDecodingDiagnosticsBuilder(context);
        try {
            PdfUnderstandingPageResult result = RunPage(context, cancellationToken);
            mappingFailure = context.InspectionTextRecovery?.FirstMappingFailure;
            return result;
        } catch {
            context.CompleteOperation();
            throw;
        } finally {
            context.InspectionTextRecovery = null;
        }
    }

    private PdfUnderstandingPageResult RunPage(PdfUnderstandingPageContext context, CancellationToken cancellationToken) {
        IReadOnlyList<PdfTextSpan> runs = NotNull(_glyphDecoding.Decode(context), nameof(IPdfGlyphDecodingStage));
        cancellationToken.ThrowIfCancellationRequested();
        EnsureCount((long)runs.Count + (context.InspectionTextRecovery?.OmittedRunCount ?? 0), _limits.MaxRunsPerPage, nameof(_limits.MaxRunsPerPage));
        EnsureTextCharacters(runs.Select(static run => run.Text), _limits.MaxTextCharactersPerPage, nameof(_limits.MaxTextCharactersPerPage));
        runs = TextLayoutEngine.FilterIgnoredPageBands(
            runs,
            context.Page,
            _layout,
            context.ConsumeWorkCallback,
            context.CancellationCheck);
        EnsureCount(runs.Count, _limits.MaxRunsPerPage, nameof(_limits.MaxRunsPerPage));
        EnsureTextCharacters(runs.Select(static run => run.Text), _limits.MaxTextCharactersPerPage, nameof(_limits.MaxTextCharactersPerPage));
        runs = FilterUndecodableRuns(context, runs);
        // Like undecodable runs, copies stay in the raw evidence for inspection and redaction.
        HashSet<int> copies = new PdfRepeatedPaint(runs, context.ConsumeWorkCallback).Copies;
        if (copies.Count > 0) {
            context.ConsumeWork(runs.Count);
            runs = runs.Where((_, index) => !copies.Contains(index)).ToList().AsReadOnly();
        }
        if (!_restrictLogicalProjectionToReadingOrder &&
            ReferenceEquals(_semanticClassification, PdfAdvancedUnderstandingStages.SemanticClassification) &&
            ReferenceEquals(_imageRegionDetection, PdfAdvancedUnderstandingStages.ImageRegionDetection)) {
            PdfUnderstandingReadingFrame? frame = PdfUnderstandingReadingFrame.TryCreate(context, runs);
            if (frame is not null) {
                runs = frame.ProjectRuns(runs);
                context.SetReadingFrame(frame);
            }
        }
        context.DecodedRuns = runs;
        cancellationToken.ThrowIfCancellationRequested();
        var trace = new List<PdfUnderstandingStageTrace>(8);
        trace.Add(new PdfUnderstandingStageTrace("glyph-decoding", _glyphDecoding.GetType(), 0, runs.Count) { SkippedBodyLetters = context.SkippedBodyLetters });
        IReadOnlyList<PdfUnderstandingWord> words = NotNull(_wordGrouping.GroupWords(context, runs), nameof(IPdfWordGroupingStage));
        EnsureCount(words.Count, _limits.MaxWordsPerPage, nameof(_limits.MaxWordsPerPage));
        EnsureTextCharacters(words.Select(static word => word.Text), _limits.MaxTextCharactersPerPage, nameof(_limits.MaxTextCharactersPerPage));
        cancellationToken.ThrowIfCancellationRequested();
        trace.Add(new PdfUnderstandingStageTrace("word-grouping", _wordGrouping.GetType(), runs.Count, words.Count));
        IReadOnlyList<PdfUnderstandingLine> lines = NotNull(_lineGrouping.GroupLines(context, words), nameof(IPdfLineGroupingStage));
        EnsureCount(lines.Count, _limits.MaxLinesPerPage, nameof(_limits.MaxLinesPerPage));
        cancellationToken.ThrowIfCancellationRequested();
        trace.Add(new PdfUnderstandingStageTrace("line-grouping", _lineGrouping.GetType(), words.Count, lines.Count));
        long consumedBeforeTables = context.WorkUnitsConsumed;
        List<PdfUnderstandingStageTrace>? traceBeforeTables = context.SkipPaintedBorders ? new List<PdfUnderstandingStageTrace>(trace) : null;
        // A page whose tables the tagged structure is expected to supply holds back the built-in detection entirely; the
        // read then either takes its tables from the tags or analyses it again with detection.
        // Pages in a reading frame keep detection: tagged tables are read in page coordinates and segmentation runs in the
        // frame's.
        bool holdDetection = traceBeforeTables is not null && context.ReadingFrame is null &&
            ReferenceEquals(_tableDetection, PdfAdvancedUnderstandingStages.TableDetection);
        // A held page stops at its lines, which is all the tagged read needs; it is segmented once, afterwards, either
        // with its tagged tables or after detection.
        PdfUnderstandingPageResult result = holdDetection
            ? new PdfUnderstandingPageResult(
                context.PageNumber,
                runs,
                words,
                lines,
                Array.Empty<PdfUnderstandingRegion>(),
                Array.Empty<PdfUnderstandingRegion>(),
                Array.Empty<PdfReadingOrderEvidence>(),
                Array.Empty<PdfUnderstandingSemanticElement>(),
                trace.AsReadOnly(),
                context.ConsumeWorkCallback,
                context.CancellationCheck,
                context.CompleteOperation,
                logicalProjectionLines: null,
                restrictLogicalProjectionToReadingOrder: _restrictLogicalProjectionToReadingOrder,
                tableCandidates: Array.Empty<PdfUnderstandingTableCandidate>(),
                imagePlacements: GetResultImagePlacements(context, cancellationToken),
                imageRegions: Array.Empty<PdfUnderstandingImageRegion>(),
                maxWorkUnitsPerPage: context.MaxWorkUnitsPerPage,
                textDecodingDiagnostics: context.TextDecodingDiagnostics)
            : RunFromLines(context, runs, words, lines,
                NotNull(_tableDetection.DetectTables(context, lines), nameof(IPdfTableDetectionStage)),
                _tableDetection.GetType(), trace, cancellationToken);
        if (traceBeforeTables is not null) {
            result.RedoWithPaintedBorders = () => {
                using PdfReadPage.DecodedContentReuseScope contentReuse = context.Page.ReuseDecodedContent();
                context.RewindWork(consumedBeforeTables);
                context.SkipPaintedBorders = false;
                var redoTrace = new List<PdfUnderstandingStageTrace>(traceBeforeTables);
                IReadOnlyList<PdfUnderstandingTableCandidate> tables = NotNull(
                    _tableDetection.DetectTables(context, lines),
                    nameof(IPdfTableDetectionStage));
                return RunFromLines(context, runs, words, lines, tables, _tableDetection.GetType(), redoTrace, cancellationToken);
            };
            if (holdDetection) {
                result.WithTablesFromTags = tables => {
                    using PdfReadPage.DecodedContentReuseScope contentReuse = context.Page.ReuseDecodedContent();
                    context.RewindWork(consumedBeforeTables);
                    // Text the tags place outside every table may still be laid out as one (a grid tagged as a
                    // paragraph): detection over the remaining lines decides, and any table it finds leaves the page to
                    // full detection.
                    List<PdfUnderstandingLine> remaining = LinesOutsideTables(lines, tables, context.DecodedRuns, out List<PdfTextSpan> remainingRuns);
                    if (remaining.Count >= 2) {
                        // Detection rebuilds its lines from the page's runs, so it sees only the runs outside the tables.
                        IReadOnlyList<PdfTextSpan> pageRuns = context.DecodedRuns;
                        context.DecodedRuns = remainingRuns;
                        try {
                            if (PdfAdvancedTableDetectionStage.HasTableOutsideTags(context, remaining)) return null;
                        } finally {
                            context.DecodedRuns = pageRuns;
                        }
                    }
                    context.RewindWork(consumedBeforeTables);
                    var taggedTrace = new List<PdfUnderstandingStageTrace>(traceBeforeTables);
                    return RunFromLines(context, runs, words, lines, tables, typeof(PdfDocumentSemanticEnricher), taggedTrace, cancellationToken);
                };
            }
        }
        return result;
    }

    /// <summary>
    /// The lines with a visible run that none of the tables holds, and the page's decoded runs that none of them holds.
    /// </summary>
    private static List<PdfUnderstandingLine> LinesOutsideTables(
        IReadOnlyList<PdfUnderstandingLine> lines,
        IReadOnlyList<PdfUnderstandingTableCandidate> tables,
        IReadOnlyList<PdfTextSpan> pageRuns,
        out List<PdfTextSpan> remainingRuns) {
        var tableRuns = new PdfRunSet();
        foreach (PdfUnderstandingTableCandidate table in tables) {
            IReadOnlyList<PdfTextSpan> runs = table.NativeSourceRuns;
            for (int index = 0; index < runs.Count; index++) tableRuns.Add(runs[index]);
        }
        remainingRuns = new List<PdfTextSpan>();
        for (int index = 0; index < pageRuns.Count; index++) {
            if (!tableRuns.Contains(pageRuns[index])) remainingRuns.Add(pageRuns[index]);
        }
        var remaining = new List<PdfUnderstandingLine>();
        foreach (PdfUnderstandingLine line in lines) {
            bool outside = false;
            for (int wordIndex = 0; wordIndex < line.Words.Count && !outside; wordIndex++) {
                IReadOnlyList<PdfTextSpan> wordRuns = line.Words[wordIndex].SourceRuns;
                for (int runIndex = 0; runIndex < wordRuns.Count; runIndex++) {
                    PdfTextSpan run = wordRuns[runIndex];
                    if (!run.IsArtifactContent && !string.IsNullOrWhiteSpace(run.Text) && !tableRuns.Contains(run)) { outside = true; break; }
                }
            }
            if (outside) remaining.Add(line);
        }
        return remaining;
    }

    private PdfUnderstandingPageContext CreateContext(
        PdfReadPage page,
        int pageNumber,
        CancellationToken cancellationToken) {
        var context = new PdfUnderstandingPageContext(
            page,
            pageNumber,
            _layout,
            _limits.MaxTextCharactersPerPage,
            _limits.MaxWordsPerPage,
            _limits.MaxWorkUnitsPerPage,
        cancellationToken) {
            MaxTableCandidatesPerPage = _limits.MaxTableCandidatesPerPage,
            InferTableHeaderFromColumnTypes = _limits.InferTableHeaderFromColumnTypes,
            MaxImageCaptionCandidatesPerPage = _limits.MaxImageCaptionCandidatesPerPage
        };
        if (_includeImages) context.ImagePlacements = GetImagePlacements(context, cancellationToken);
        return context;
    }

    private IReadOnlyList<PdfImagePlacement> GetImagePlacements(
        PdfUnderstandingPageContext context, CancellationToken cancellationToken) =>
        context.Page.GetImagePlacements(context.PageNumber, _limits.MaxImageRegionsPerPage, nameof(_limits.MaxImageRegionsPerPage),
            context.ConsumeWorkCallback, context.CancellationCheck, cancellationToken, prepareOutputIntent: _includeImages,
            readsText: ReferenceEquals(_glyphDecoding, PdfAdvancedUnderstandingStages.GlyphDecoding));

    private IReadOnlyList<PdfImagePlacement> GetResultImagePlacements(
        PdfUnderstandingPageContext context, CancellationToken cancellationToken) =>
        // Placement-only evidence follows text/table inference so lean extraction keeps its usual stage inputs.
        _collectImagePlacements && !_includeImages
            ? GetImagePlacements(context, cancellationToken) : context.ImagePlacements;

    private PdfUnderstandingPageResult RunFromLines(
        PdfUnderstandingPageContext context,
        IReadOnlyList<PdfTextSpan> runs,
        IReadOnlyList<PdfUnderstandingWord> words,
        IReadOnlyList<PdfUnderstandingLine> lines,
        IReadOnlyList<PdfUnderstandingTableCandidate> tableCandidates,
        Type tableProviderType,
        List<PdfUnderstandingStageTrace> trace,
        CancellationToken cancellationToken) {
        EnsureCount(tableCandidates.Count, _limits.MaxTableCandidatesPerPage, nameof(_limits.MaxTableCandidatesPerPage));
        EnsureTableCandidateArtifacts(
            context,
            tableCandidates,
            _limits.MaxLinesPerPage,
            _limits.MaxWordsPerPage,
            _limits.MaxTextCharactersPerPage);
        context.TableCandidates = tableCandidates;
        cancellationToken.ThrowIfCancellationRequested();
        trace.Add(new PdfUnderstandingStageTrace("table-detection", tableProviderType, lines.Count, tableCandidates.Count) { SkippedTableBorders = context.SkippedTableBorders });
        IReadOnlyList<PdfUnderstandingRegion> regions = NotNull(_pageSegmentation.Segment(context, lines), nameof(IPdfPageSegmentationStage));
        EnsureCount(regions.Count, _limits.MaxRegionsPerPage, nameof(_limits.MaxRegionsPerPage));
        cancellationToken.ThrowIfCancellationRequested();
        trace.Add(new PdfUnderstandingStageTrace("page-segmentation", _pageSegmentation.GetType(), lines.Count, regions.Count));
        IReadOnlyList<PdfUnderstandingRegion> ordered = NotNull(_readingOrder.Order(context, regions), nameof(IPdfReadingOrderStage));
        EnsureCount(ordered.Count, _limits.MaxRegionsPerPage, nameof(_limits.MaxRegionsPerPage));
        cancellationToken.ThrowIfCancellationRequested();
        trace.Add(new PdfUnderstandingStageTrace("reading-order", _readingOrder.GetType(), regions.Count, ordered.Count));
        IReadOnlyList<PdfReadingOrderEvidence> readingOrderEvidence = BuildReadingOrderEvidence(ordered, _readingOrder.GetType());
        IReadOnlyList<PdfUnderstandingSemanticElement> elements = NotNull(_semanticClassification.Classify(context, ordered), nameof(IPdfSemanticClassificationStage));
        EnsureCount(elements.Count, _limits.MaxRegionsPerPage, nameof(_limits.MaxRegionsPerPage));
        cancellationToken.ThrowIfCancellationRequested();
        trace.Add(new PdfUnderstandingStageTrace("semantic-classification", _semanticClassification.GetType(), ordered.Count, elements.Count));
        IReadOnlyList<PdfUnderstandingImageRegion> imageRegions = _includeImages ? NotNull(
            _imageRegionDetection.Detect(context, elements),
            nameof(IPdfImageRegionDetectionStage)) : Array.Empty<PdfUnderstandingImageRegion>();
        EnsureCount(imageRegions.Count, _limits.MaxImageRegionsPerPage, nameof(_limits.MaxImageRegionsPerPage));
        EnsureImageRegionArtifacts(context, imageRegions, elements);
        cancellationToken.ThrowIfCancellationRequested();
        if (_includeImages) trace.Add(new PdfUnderstandingStageTrace(
            "image-region-detection",
            _imageRegionDetection.GetType(),
            context.ImagePlacements.Count,
            imageRegions.Count));
        var result = new PdfUnderstandingPageResult(
            context.PageNumber,
            runs,
            words,
            lines,
            regions,
            ordered,
            readingOrderEvidence,
            elements,
            trace.AsReadOnly(),
            context.ConsumeWorkCallback,
            context.CancellationCheck,
            context.CompleteOperation,
            logicalProjectionLines: null,
            restrictLogicalProjectionToReadingOrder: _restrictLogicalProjectionToReadingOrder,
            tableCandidates: tableCandidates,
            imagePlacements: GetResultImagePlacements(context, cancellationToken),
            imageRegions: imageRegions,
            maxWorkUnitsPerPage: context.MaxWorkUnitsPerPage,
            textDecodingDiagnostics: context.TextDecodingDiagnostics);
        return context.ReadingFrame is null ? result : context.ReadingFrame.Restore(result);
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfReadingOrderEvidence> BuildReadingOrderEvidence(IReadOnlyList<PdfUnderstandingRegion> ordered, Type providerType) {
        var result = new PdfReadingOrderEvidence[ordered.Count];
        IReadOnlyList<PdfInferenceEvidence> evidence = PdfInference.SingleEvidence(new PdfInferenceEvidence(
            "reading-order-provider",
            "Reading order was produced by " + providerType.FullName + ".",
            0.5D));
        for (int i = 0; i < ordered.Count; i++) {
            // Direction and bidi metadata are not yet part of positioned-text contracts. Do not
            // manufacture confidence by comparing a provider result with an LTR-only geometry rule.
            result[i] = new PdfReadingOrderEvidence(i, ordered[i], ordered[i].Confidence, evidence);
        }
        return Array.AsReadOnly(result);
    }

    private static IReadOnlyList<T> NotNull<T>(IReadOnlyList<T>? value, string stage) => value ?? throw new InvalidOperationException(stage + " returned null.");

    private static void ValidateLimit(int value, string name) {
        if (value <= 0) throw new ArgumentOutOfRangeException(name);
    }

    private static void ValidateLimit(long value, string name) {
        if (value <= 0) throw new ArgumentOutOfRangeException(name);
    }

    private static void EnsureCount(long actual, int maximum, string limitName) {
        if (actual > maximum) throw PdfReadLimit.Exceeded(limitName, maximum, actual);
    }

    private static void EnsureTextCharacters(IEnumerable<string?> values, int maximum, string limitName) {
        long total = 0;
        foreach (string? value in values) {
            total = checked(total + (value?.Length ?? 0));
            if (total > maximum) throw PdfReadLimit.Exceeded(limitName, maximum, total);
        }
    }

    private static void EnsureImageRegionArtifacts(
        PdfUnderstandingPageContext context,
        IReadOnlyList<PdfUnderstandingImageRegion> imageRegions,
        IReadOnlyList<PdfUnderstandingSemanticElement> semanticElements) {
        if (imageRegions.Count != context.ImagePlacements.Count) {
            throw new InvalidOperationException(
                nameof(IPdfImageRegionDetectionStage) + " must return exactly one region per visible image placement.");
        }
        var expectedPlacements = new HashSet<PdfImagePlacement>(context.ImagePlacements);
        var observedPlacements = new HashSet<PdfImagePlacement>();
        var expectedSemanticElements = new HashSet<PdfUnderstandingSemanticElement>(semanticElements);
        for (int index = 0; index < imageRegions.Count; index++) {
            context.ConsumeWork();
            PdfUnderstandingImageRegion region = imageRegions[index]
                ?? throw new InvalidOperationException(nameof(IPdfImageRegionDetectionStage) + " returned a null image region.");
            if (!expectedPlacements.Contains(region.Placement) || !observedPlacements.Add(region.Placement)) {
                throw new InvalidOperationException(
                    nameof(IPdfImageRegionDetectionStage) + " must represent each input image placement exactly once.");
            }
            if (region.Caption is not null && !expectedSemanticElements.Contains(region.Caption)) {
                throw new InvalidOperationException(
                    nameof(IPdfImageRegionDetectionStage) + " returned a caption outside the semantic-stage result.");
            }
        }
    }

    private static void EnsureTableCandidateArtifacts(
        PdfUnderstandingPageContext context,
        IReadOnlyList<PdfUnderstandingTableCandidate> candidates,
        int maximumLines,
        int maximumCells,
        int maximumCharacters) {
        long rows = 0;
        long cells = 0;
        long sourceLines = 0;
        long characters = 0;
        for (int candidateIndex = 0; candidateIndex < candidates.Count; candidateIndex++) {
            context.ConsumeWork();
            PdfUnderstandingTableCandidate candidate = candidates[candidateIndex]
                ?? throw new InvalidOperationException(nameof(IPdfTableDetectionStage) + " returned a null table candidate.");
            AddCharacters(candidate.DetectionKind);
            EnsureCount(candidate.Columns.Count, maximumCells, nameof(PdfUnderstandingPipelineOptions.MaxWordsPerPage));
            context.ConsumeWork(candidate.Columns.Count);
            rows = AddAndEnsure(rows, candidate.Rows.Count, maximumLines, nameof(PdfUnderstandingPipelineOptions.MaxLinesPerPage));
            sourceLines = AddAndEnsure(sourceLines, candidate.SourceLines.Count, maximumLines, nameof(PdfUnderstandingPipelineOptions.MaxLinesPerPage));
            context.ConsumeWork(candidate.SourceLines.Count + 1L);
            for (int rowIndex = 0; rowIndex < candidate.Rows.Count; rowIndex++) {
                context.ConsumeWork();
                IReadOnlyList<string> row = candidate.Rows[rowIndex];
                cells = AddAndEnsure(cells, row.Count, maximumCells, nameof(PdfUnderstandingPipelineOptions.MaxWordsPerPage));
                context.ConsumeWork(row.Count + 1L);
                for (int cellIndex = 0; cellIndex < row.Count; cellIndex++) AddCharacters(row[cellIndex]);
            }
            for (int evidenceIndex = 0; evidenceIndex < candidate.Evidence.Count; evidenceIndex++) {
                context.ConsumeWork();
                AddCharacters(candidate.Evidence[evidenceIndex].Code);
                AddCharacters(candidate.Evidence[evidenceIndex].Message);
            }
        }

        void AddCharacters(string? value) {
            characters = AddAndEnsure(characters, value?.Length ?? 0, maximumCharacters, nameof(PdfUnderstandingPipelineOptions.MaxTextCharactersPerPage));
        }
    }

    private static long AddAndEnsure(long current, long additional, long maximum, string limitName) {
        long total;
        try {
            total = checked(current + additional);
        } catch (OverflowException) {
            throw PdfReadLimit.Exceeded(limitName, maximum, long.MaxValue);
        }
        if (total > maximum) {
            throw PdfReadLimit.Exceeded(limitName, maximum, total);
        }
        return total;
    }
}
