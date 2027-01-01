namespace OfficeIMO.Pdf;

/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed partial class PdfLogicalPage {
    /// <summary>True for the empty page that stands in for one whose object is damaged or missing.</summary>
    internal bool IsMissingFromSource { get; private set; }

    internal static PdfLogicalPage From(
        PdfReadDocument document,
        PdfReadPage page,
        int pageNumber,
        PdfTextLayoutOptions? options,
        IReadOnlyList<PdfLogicalFormWidget>? pageFormWidgets = null,
        PdfUnderstandingPageResult? analysis = null,
        bool includeImages = true,
        bool includeFormWidgets = true,
        bool recoverDecodableText = false,
        PdfIndexedSoftMaskPngMemo? indexedSoftMaskMemo = null,
        bool headerStylesOnly = false,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        // Table styling, optional-content and visual-count passes each read the page content.
        // Decode it once for this page; every pass is still charged for what it reads.
        using PdfReadPage.DecodedContentReuseScope contentReuse = page.ReuseDecodedContent();
        var size = page.GetPageSizeInPoints();
        PdfPageGeometry geometry = page.GetGeometry();
        IReadOnlyList<PdfUnderstandingLine>? retainedLines = analysis?.LogicalProjectionLines;
        IReadOnlyList<PdfTextSpan>? retainedRuns = analysis is null
            ? null
            : analysis.RestrictLogicalProjectionToReadingOrder
                ? GetRetainedProjectionRuns(retainedLines!, cancellationToken)
                : analysis.DecodedRuns;
        IReadOnlyList<PdfUnderstandingTableCandidate>? projectedTableCandidates = analysis is null
            ? null
            : GetProjectedTableCandidates(analysis, retainedLines!, retainedRuns!, cancellationToken);
        PdfRunSet? projectedTableSourceRuns = null;
        var structured = analysis is null
            ? page.ExtractStructured(options)
            : CreateStructuredProjection(
                page,
                retainedLines!,
                projectedTableCandidates!,
                analysis,
                options,
                includeImages,
                out projectedTableSourceRuns,
                cancellationToken);
        var elements = new List<IPdfLogicalElement>();
        var textBlocks = new List<PdfLogicalTextBlock>();
        var semanticByTextBlock = new Dictionary<PdfLogicalTextBlock, PdfUnderstandingSemanticElement>();
        var tables = new List<PdfLogicalTable>();
        var images = new List<PdfLogicalImage>();
        var links = new List<PdfLogicalLinkAnnotation>();
        var formWidgets = new List<PdfLogicalFormWidget>();
        var listLines = analysis is null
            ? new HashSet<string>(structured.ListItems.Select(NormalizeForKindComparison), StringComparer.Ordinal)
            : null;
        PdfUnderstandingPageResult pageAnalysis = analysis ?? PdfUnderstandingPageResult.Empty(pageNumber);
        SemanticElementIndex semanticIndex = SemanticElementIndex.Create(pageAnalysis.Elements);
        var headingSourceRuns = analysis is null
            ? new HashSet<PdfTextSpan>(structured.Headings.SelectMany(static heading => heading.Line.Spans))
            : null;
        LogicalTableSourceIndex tableSourceIndex = LogicalTableSourceIndex.Create(
            analysis is null ? structured.MutableTablesDetailed : null,
            projectedTableCandidates,
            projectedTableSourceRuns);

        // Contents entries are projected as list items, never as paragraph text.
        HashSet<PdfTextSpan>? contentsRuns = pageAnalysis.ContentsEntries.Count == 0
            ? null
            : new HashSet<PdfTextSpan>(pageAnalysis.ContentsEntries.SelectMany(static entry => entry.Runs));
        foreach (var line in structured.LinesDetailed) {
            cancellationToken.ThrowIfCancellationRequested();
            string text = line.Text?.Trim() ?? string.Empty;
            if (text.Length == 0) {
                continue;
            }

            bool isStructuredHeading = headingSourceRuns is not null && line.Spans.Any(headingSourceRuns.Contains);
            bool isStructuredListItem = analysis is null &&
                (listLines!.Contains(NormalizeForKindComparison(text)) || ContentStructureExtractor.IsListItemText(text));
            PdfUnderstandingSemanticElement? semantic = semanticIndex.Find(line.Y, line.XStart, text, line.Spans);
            var kind = contentsRuns is not null && line.Spans.Count > 0 && line.Spans.All(contentsRuns.Contains)
                ? PdfLogicalElementKind.ListItem
                : ToLogicalKind(semantic, line, isStructuredHeading)
                ?? (isStructuredHeading
                    ? PdfLogicalElementKind.Heading
                    : isStructuredListItem
                    ? PdfLogicalElementKind.ListItem
                    : PdfLogicalElementKind.TextBlock);
            var block = new PdfLogicalTextBlock(
                pageNumber,
                kind,
                text,
                line.XStart,
                line.XEnd,
                line.Y,
                line.FontSize,
                line.Spans,
                line.SourceKind,
                line.Confidence,
                visualBounds: line.VisualBounds,
                isTableContent: tableSourceIndex.Contains(line),
                adoptSpanSnapshot: analysis is not null);
            textBlocks.Add(block);
            if (semantic is not null) semanticByTextBlock.Add(block, semantic);
            elements.Add(block);
        }

        if (pageAnalysis.LineBreakWords is { } lineBreakWords) {
            for (int index = 0; index + 1 < textBlocks.Count; index++) {
                textBlocks[index].NextLine = lineBreakWords.GetJoin(textBlocks[index].Text, textBlocks[index + 1].Text);
            }
        }

        foreach (var row in structured.LeaderRows) {
            if (row.Length < 2) {
                continue;
            }

            var leader = new PdfLogicalLeaderRow(pageNumber, row[0], row[1]);
            elements.Add(leader);
        }

        IEnumerable<PdfLogicalTable> logicalTables = analysis is null
            ? structured.TablesDetailed.Select(table => PdfLogicalTable.From(pageNumber, table))
            : projectedTableCandidates!.Select(table => PdfLogicalTable.From(pageNumber, table));
        foreach (PdfLogicalTable logicalTable in logicalTables) {
            tables.Add(logicalTable);
            elements.Add(logicalTable);
        }

        if (includeImages && tables.Count > 0) {
            PdfLogicalTableCellStyleAnalysis.Assign(page, tables, headerStylesOnly, cancellationToken);
        }

        IReadOnlyList<PdfImagePlacement> imagePlacements = !includeImages ? Array.Empty<PdfImagePlacement>() : analysis is not null
            ? pageAnalysis.ImagePlacements
            : page.GetImagePlacements(pageNumber, cancellationToken);
        Dictionary<PdfImagePlacement, PdfUnderstandingImageRegion>? imageRegionsByPlacement =
            includeImages ? IndexImageRegions(pageAnalysis.ImageRegions) : null;
        foreach (var image in includeImages
            ? page.GetImages(pageNumber, imagePlacements, indexedSoftMaskMemo, cancellationToken)
            : Array.Empty<PdfExtractedImage>()) {
            IReadOnlyList<PdfImagePlacement> matchingPlacements = MatchImagePlacements(image, imagePlacements);
            var logicalImage = new PdfLogicalImage(
                image,
                matchingPlacements,
                MatchImageRegions(matchingPlacements, imageRegionsByPlacement));
            images.Add(logicalImage);
            elements.Add(logicalImage);
        }

        IReadOnlyList<PdfLinkAnnotation> readLinkAnnotations = page.GetLinkAnnotations();
        var linkAnnotations = new List<PdfLinkAnnotation>(readLinkAnnotations.Count);
        for (int i = 0; i < readLinkAnnotations.Count; i++) {
            PdfLinkAnnotation linkAnnotation = ResolveLinkDestinationPageNumber(document, readLinkAnnotations[i], cancellationToken);
            linkAnnotations.Add(linkAnnotation);
            var logicalLink = new PdfLogicalLinkAnnotation(pageNumber, linkAnnotation);
            links.Add(logicalLink);
            elements.Add(logicalLink);
        }

        IReadOnlyList<PdfAnnotation> readAnnotations = page.GetAnnotations(cancellationToken);
        var annotations = new List<PdfAnnotation>(readAnnotations.Count);
        for (int i = 0; i < readAnnotations.Count; i++) {
            readAnnotations[i].SetPageNumber(pageNumber);
            annotations.Add(readAnnotations[i]);
        }

        if (pageFormWidgets is not null) {
            for (int widgetIndex = 0; widgetIndex < pageFormWidgets.Count; widgetIndex++) {
                PdfLogicalFormWidget logicalWidget = pageFormWidgets[widgetIndex];
                formWidgets.Add(logicalWidget);
                elements.Add(logicalWidget);
            }
        }

        IReadOnlyList<PdfPageAction> readPageActions = page.GetPageActions();
        var pageActions = new List<PdfPageAction>(readPageActions.Count);
        for (int i = 0; i < readPageActions.Count; i++) {
            pageActions.Add(readPageActions[i].WithPageNumber(pageNumber));
        }

        // Visual primitive counts, artifact counts and vector figures serve converters
        // and table-scope reports, not the logical projection. Each reparses page content, so they run on first use.
        List<PdfStructuredTable> detectedTables = structured.MutableTablesDetailed;
        IReadOnlyList<PdfFontInspectionDiagnostic> textDecodingDiagnostics = pageAnalysis.TextDecodingDiagnostics;
        Func<CancellationToken, PdfLogicalVisualPrimitiveCounts>? visualCountsSource = includeImages
            ? visualCancellationToken => ReadVisualPrimitiveCounts(page, detectedTables, recoverDecodableText,
                textDecodingDiagnostics, visualCancellationToken)
            : null;
        // Analyzed pages match their headings, paragraphs and lists directly to semantic elements.
        // The text and source-run lookups are for the extraction path without that analysis.
        var textBlockLookup = analysis is null ? CreateLogicalTextBlockLookup(textBlocks) : null;
        var textBlockSourceIndex = analysis is null ? LogicalTextBlockSourceIndex.Create(textBlocks) : null;
        var logicalPage = new PdfLogicalPage(
            pageNumber,
            size.Width,
            size.Height,
            page.RotationDegrees,
            geometry,
            elements.AsReadOnly(),
            textBlocks.AsReadOnly(),
            BuildHeadings(pageNumber, structured.MutableHeadings, textBlocks, semanticByTextBlock, semanticIndex, textBlockLookup, textBlockSourceIndex),
            analysis is null
                ? BuildParagraphs(pageNumber, structured.MutableParagraphs, textBlocks, textBlockSourceIndex!)
                : BuildParagraphsFromSemanticRegions(pageNumber, textBlocks, semanticByTextBlock),
            BuildListItems(pageNumber, structured.MutableListNodes, textBlocks, semanticByTextBlock, textBlockLookup, textBlockSourceIndex, pageAnalysis, links),
            tables.AsReadOnly(),
            images.AsReadOnly(),
            links.AsReadOnly(),
            annotations.AsReadOnly(),
            linkAnnotations.AsReadOnly(),
            formWidgets.AsReadOnly(),
            pageActions.AsReadOnly(),
            // Also decodes annotation appearances, so the read keeps enforcing their stream limits.
            page.HasOptionalContentUsage(cancellationToken),
            pageAnalysis,
            includesImages: includeImages, includesFormWidgets: includeFormWidgets);
        logicalPage.IsMissingFromSource = page.IsMissingFromSource;
        logicalPage._visualPrimitiveCountsSource = visualCountsSource;
        if (annotations.Exists(static annotation => annotation.IsTextMarkup)) logicalPage._markupTextSource = page;
        logicalPage._omittedArtifactTextSource = deferredCancellationToken =>
            page.GetOmittedArtifactTextSpans(deferredCancellationToken, recoverDecodableText);
        if (textDecodingDiagnostics.Count > 0) logicalPage._unmappedTextSource = deferredCancellationToken => new HashSet<double>(
            page.GetTextSpans(deferredCancellationToken, recoverDecodableText ? static (_, _) => { } : null)
                .Where(static span => span.IsVisible && span.DecodingEvidence.FailureCode != null && span.PartlyMappedText == null)
                .Select(static span => span.PaintOrder));
        logicalPage._vectorFiguresSource = includeImages
            ? figureCancellationToken => logicalPage.GetUnrepresentedVectorPrimitiveCount(figureCancellationToken) >= 6
                ? PdfLogicalVectorFigureAnalysis.Detect(page, textBlocks, tables, imagePlacements, figureCancellationToken)
                : Array.Empty<PdfLogicalVectorFigure>()
            : null;
        return logicalPage;
    }

    private static PdfLogicalVisualPrimitiveCounts ReadVisualPrimitiveCounts(
        PdfReadPage page,
        IReadOnlyList<PdfStructuredTable> detectedTables,
        bool recoverDecodableText,
        IReadOnlyList<PdfFontInspectionDiagnostic> textDecodingDiagnostics,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        try {
            (int total, int unrepresented) = page.GetVisibleVisualPrimitiveCounts(detectedTables, cancellationToken);
            return new PdfLogicalVisualPrimitiveCounts(total, unrepresented, available: true);
        } catch (PdfUnsupportedTextMappingException) when (recoverDecodableText &&
            textDecodingDiagnostics.Any(static diagnostic => diagnostic.Code == PdfFontInspectionDiagnosticCode.UnmappableText)) {
            // Keep the recovered text and image assets without certifying visual counts from a failed paint pass.
            cancellationToken.ThrowIfCancellationRequested();
            return default;
        }
    }
}
