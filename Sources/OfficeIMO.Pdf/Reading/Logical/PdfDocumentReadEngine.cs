namespace OfficeIMO.Pdf;

/// <summary>Single owner for parser-backed semantic reconstruction.</summary>
internal static partial class PdfDocumentReadEngine {
    internal static PdfLogicalPage ReadLogicalPage(
        PdfReadDocument document,
        int pageNumber,
        IReadOnlyDictionary<int, IReadOnlyList<PdfLogicalFormWidget>> formWidgetsByPageNumber,
        CancellationToken cancellationToken) {
        document.DemandContentExtraction("logical object");
        cancellationToken.ThrowIfCancellationRequested();
        PdfReadPage rawPage = document.Pages[pageNumber - 1];
        using PdfReadPage.DecodedContentReuseScope contentReuse =
            rawPage.ReuseDecodedContent(shareOperations: document.CatalogDictionary?.Items.ContainsKey("StructTreeRoot") != true);
        var layout = new PdfTextLayoutOptions();
        var pipeline = new PdfUnderstandingPipeline(layout, new PdfUnderstandingPipelineOptions { MaxPages = 1 });
        PdfUnderstandingPageResult analysis = pipeline.RunPages(document, new[] { pageNumber }, cancellationToken)[0];
        formWidgetsByPageNumber.TryGetValue(pageNumber, out IReadOnlyList<PdfLogicalFormWidget>? pageFormWidgets);
        PdfLogicalPage page = PdfLogicalPage.From(document, rawPage, pageNumber,
            layout, pageFormWidgets, analysis, cancellationToken: cancellationToken);
        analysis.CompleteOperation();
        return page;
    }

    internal static PdfDocumentReadResult Read(
        PdfDocument source,
        PdfLoadOptions options,
        CancellationToken cancellationToken) {
        Guard.NotNull(source, nameof(source));
        Guard.NotNull(options, nameof(options));
        cancellationToken.ThrowIfCancellationRequested();

        return Read(source.GetReadDocument(GetSourceReadOptions(source, options), cancellationToken), options, cancellationToken);
    }

    /// <summary>
    /// Reads the pages for a caller that keeps only their Markdown, without the document-wide details and table
    /// styling that a result handed to the user carries.
    /// </summary>
    internal static IReadOnlyList<PdfLogicalPage> ReadMarkdownPages(
        PdfDocument source,
        PdfLoadOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfReadDocument document = source.GetReadDocument(GetSourceReadOptions(source, options), cancellationToken);
        IReadOnlyList<PdfUnderstandingPageResult> analyses = AnalyzePages(document, options, out int[] pageNumbers, out _, cancellationToken);
        IReadOnlyList<PdfLogicalPage> pages = PdfDocumentReadResult.BuildPages(
            document, options.LayoutOptions, pageNumbers, analyses, options.Profile,
            PdfPageRangeObjectFilter.ShouldUseDocumentWideObjects(document.Pages.Count, pageNumbers), out _,
            options.IncludeImages, options.IncludeFormWidgets, recoverDecodableText: false, headerStylesOnly: true, cancellationToken);
        CompleteOperations(analyses);
        return pages;
    }

    private static void CompleteOperations(IReadOnlyList<PdfUnderstandingPageResult> analyses) {
        for (int pageIndex = 0; pageIndex < analyses.Count; pageIndex++) analyses[pageIndex].CompleteOperation();
    }

    /// <summary>
    /// Pages are parsed with the settings the document was opened with. Artifact text changes which content a page
    /// yields, so a read that asks for it uses the source parsed once with artifact text included.
    /// </summary>
    internal static PdfLoadOptions GetSourceReadOptions(PdfDocument source, PdfLoadOptions? options) =>
        options?.IncludeArtifactText == true ? source.ArtifactTextReadOptions : source.ReadOptions;

    internal static PdfDocumentReadResult Read(
        PdfReadDocument document,
        PdfLoadOptions options,
        CancellationToken cancellationToken = default) =>
        Read(document, options, out _, cancellationToken);

    internal static PdfDocumentReadResult Read(
        PdfReadDocument document,
        PdfLoadOptions options,
        out IReadOnlyList<PdfUnderstandingPageResult> pageAnalyses,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(document, nameof(document));
        Guard.NotNull(options, nameof(options));
        cancellationToken.ThrowIfCancellationRequested();
        IReadOnlyList<PdfUnderstandingPageResult> analyses = AnalyzePages(document, options, out int[] pageNumbers, out pageAnalyses, cancellationToken);
        PdfDocumentReadResult result = PdfDocumentReadResult.FromPageNumbers(
            document,
            options.LayoutOptions,
            pageNumbers,
            analyses,
            options.Profile,
            cancellationToken,
            includeImages: options.IncludeImages,
            includeFormWidgets: options.IncludeFormWidgets);
        cancellationToken.ThrowIfCancellationRequested();
        CompleteOperations(analyses);
        foreach (int pageNumber in pageNumbers) document.Pages[pageNumber - 1].ReleaseCollectedTablePaint();
        return result;
    }

    private static IReadOnlyList<PdfUnderstandingPageResult> AnalyzePages(
        PdfReadDocument document,
        PdfLoadOptions options,
        out int[] selectedPageNumbers,
        out IReadOnlyList<PdfUnderstandingPageResult> pageAnalyses,
        CancellationToken cancellationToken) {
        int[] pageNumbers = selectedPageNumbers = options.PageSelector?.Resolve(document.Pages.Count).ToArray()
            ?? Enumerable.Range(1, document.Pages.Count).ToArray();
        PdfUnderstandingPipelineOptions pipelineOptions = PdfUnderstandingPipelineOptions.Resolve(options.Pipeline);
        var pipeline = new PdfUnderstandingPipeline(options.LayoutOptions, pipelineOptions, options.IncludeImages);
        bool structured = options.Profile == PdfReadProfile.Structured;
        // Both profiles take a page's tables from its tagged structure when that structure passes its checks: tags are
        // better evidence than geometry, and detection on those pages would be done only to be discarded. Those pages
        // hold detection and the border pass back; any whose tagged tables then fall back, or (structured) that also
        // hold a table found in their geometry, are analysed again with them. The fast read uses no other document-wide
        // evidence.
        PdfDocumentSemanticEnricher.TaggedTableReads? taggedTables =
            PdfDocumentSemanticEnricher.PrepareTaggedTables(document, pipelineOptions.MaxDocumentWorkUnits, cancellationToken);
        if (taggedTables is not null) taggedTables.InferHeaderFromColumnTypes = pipelineOptions.InferTableHeaderFromColumnTypes;
        pageAnalyses = pipeline.RunPages(document, pageNumbers, taggedTables?.Pages,
            sharePageOperations: structured && !document.HasTaggedContent, options.MaxDegreeOfParallelism, cancellationToken);
        if (taggedTables is not null) {
            // Pages whose tagged tables fail, or that none supplies, are known before enrichment: the reads
            // depend only on the pages' text, which the second analysis keeps, so enrichment reuses them.
            bool[] fallBack = PdfDocumentSemanticEnricher.ReadTaggedTables(
                document, pageNumbers, pageAnalyses, taggedTables, pipelineOptions.MaxDocumentWorkUnits, cancellationToken);
            pageAnalyses = TakeTablesFromTags(pageAnalyses, fallBack) ?? pageAnalyses;
            pageAnalyses = Redo(pageAnalyses, pageIndex => fallBack[pageIndex]) ?? pageAnalyses;
        }
        IReadOnlyList<PdfUnderstandingPageResult> analyses = pageAnalyses;
        if (structured) {
            analyses = Enrich(pageAnalyses);
            if (taggedTables is not null) {
                // A page keeps the skip only when every table on it came from tags; a table found in the geometry
                // beside them may still need its borders.
                IReadOnlyList<PdfUnderstandingPageResult> enriched = analyses;
                IReadOnlyList<PdfUnderstandingPageResult>? redone = Redo(pageAnalyses, pageIndex =>
                    enriched[pageIndex].TableCandidates.Any(static table => table.TaggedSegment is null));
                if (redone is not null) {
                    pageAnalyses = redone;
                    analyses = Enrich(pageAnalyses);
                }
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        return analyses;

        // A page whose tables all pass their tagged checks and read as data, whose every visible run the structure tree
        // binds and that is selected once is segmented with its tagged tables, without geometric detection. Any other page that held
        // detection back is marked to be analysed again with it.
        IReadOnlyList<PdfUnderstandingPageResult>? TakeTablesFromTags(IReadOnlyList<PdfUnderstandingPageResult> pages, bool[] fallBack) {
            PdfUnderstandingPageResult[]? replaced = null;
            for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
                PdfUnderstandingPageResult page = pages[pageIndex];
                if (page.WithTablesFromTags is not { } withTables) continue;
                int pageNumber = pageNumbers[pageIndex];
                IReadOnlyList<PdfUnderstandingTableCandidate>? tables = fallBack[pageIndex] ||
                    taggedTables!.RepeatedPages?.Contains(pageNumber) == true
                    ? null
                    : PdfDocumentSemanticEnricher.GetTaggedTables(taggedTables!, pageNumber);
                // A tagged table that lays the page out (a title in a cell, a single row, prose cells) leaves the page
                // to geometry, so its headings and paragraphs are found as on any other page.
                if (tables is not null && tables.Count > 0 &&
                    !tables.Any(PdfDocumentSemanticEnricher.LooksLikeLayout) &&
                    PdfDocumentSemanticEnricher.IsFullyTagged(document, taggedTables!, pageNumber, page,
                        pipelineOptions.MaxDocumentWorkUnits, cancellationToken) &&
                    withTables(tables) is { } taken) {
                    replaced ??= pages.ToArray();
                    replaced[pageIndex] = taken;
                } else {
                    fallBack[pageIndex] = true;
                }
            }
            return replaced is null ? null : Array.AsReadOnly(replaced);
        }

        // Analyses again, with the painted-border pass, the pages that skipped it and match; null when none does.
        static IReadOnlyList<PdfUnderstandingPageResult>? Redo(IReadOnlyList<PdfUnderstandingPageResult> pages, Func<int, bool> needed) {
            PdfUnderstandingPageResult[]? redone = null;
            for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
                if (pages[pageIndex].RedoWithPaintedBorders is not { } redo || !needed(pageIndex)) continue;
                redone ??= pages.ToArray();
                redone[pageIndex] = redo();
            }
            return redone is null ? null : Array.AsReadOnly(redone);
        }

        IReadOnlyList<PdfUnderstandingPageResult> Enrich(IReadOnlyList<PdfUnderstandingPageResult> pages) =>
            PdfDocumentSemanticEnricher.Enrich(
                document,
                pageNumbers,
                pages,
                options.LayoutOptions,
                pipelineOptions.MaxRegionsPerPage,
                pipelineOptions.MaxDocumentWorkUnits,
                pipelineOptions.InferTableHeaderFromColumnTypes,
                cancellationToken,
                taggedTables);
    }
}
