using OfficeIMO.Pdf;

namespace OfficeIMO.Reader.Pdf;

/// <summary>
/// PDF ingestion adapter for <see cref="OfficeDocumentReader"/>.
/// </summary>
internal static partial class PdfReaderAdapter {
    private const double HighConfidenceTableThreshold = 0.95D;

    /// <summary>
    /// Reads a PDF file and emits normalized page-aware chunks.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(string pdfPath, ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(pdfPath);
        if (pdfPath.Length == 0) throw new ArgumentException("PDF path cannot be empty.", nameof(pdfPath));
        if (!File.Exists(pdfPath)) throw new FileNotFoundException($"PDF file '{pdfPath}' doesn't exist.", pdfPath);

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        var effectivePdfOptions = ReaderPdfOptionsCloner.CloneOrDefault(pdfOptions);
        ReaderInputLimits.EnforceFileSize(pdfPath, effectiveReaderOptions.MaxInputBytes);
        var source = new SourceMetadata(ReaderSource.FromPath(pdfPath, effectiveReaderOptions.ComputeHashes, cancellationToken));

        PdfDocument pdf = OpenReaderPdf(pdfPath, effectiveReaderOptions, effectivePdfOptions, cancellationToken);
        PdfInspectionReadResult? inspection = LoadInspection(pdf, source, effectiveReaderOptions, effectivePdfOptions, cancellationToken);
        PdfDocumentReadResult document = inspection?.Document ?? LoadDocument(pdf, effectiveReaderOptions, effectivePdfOptions, cancellationToken);
        foreach (var chunk in Read(document, source, effectiveReaderOptions, effectivePdfOptions, applyPageRanges: false, cancellationToken, pdf)) {
            yield return chunk;
        }
        foreach (ReaderChunk warning in BuildInspectionWarningChunks(inspection, source, includeWarningText: !effectivePdfOptions.AllowPartialPageResults)) yield return warning;
    }

    /// <summary>
    /// Reads a PDF stream and emits normalized page-aware chunks.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(Stream pdfStream, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(pdfStream);
        if (!pdfStream.CanRead) throw new ArgumentException("PDF stream must be readable.", nameof(pdfStream));

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        var effectivePdfOptions = ReaderPdfOptionsCloner.CloneOrDefault(pdfOptions);
        var source = new SourceMetadata(ReaderSource.FromName(sourceName, "document.pdf", effectiveReaderOptions));

        cancellationToken.ThrowIfCancellationRequested();
        PdfDocument pdf = OpenReaderPdf(pdfStream, effectiveReaderOptions, effectivePdfOptions, cancellationToken);
        MeasurePdf(source, pdfStream, pdf, effectiveReaderOptions.ComputeHashes);
        PdfInspectionReadResult? inspection = LoadInspection(pdf, source, effectiveReaderOptions, effectivePdfOptions, cancellationToken);
        PdfDocumentReadResult document = inspection?.Document ?? LoadDocument(pdf, effectiveReaderOptions, effectivePdfOptions, cancellationToken);
        foreach (var chunk in Read(document, source, effectiveReaderOptions, effectivePdfOptions, applyPageRanges: false, cancellationToken, pdf)) {
            yield return chunk;
        }
        foreach (ReaderChunk warning in BuildInspectionWarningChunks(inspection, source, includeWarningText: !effectivePdfOptions.AllowPartialPageResults)) yield return warning;
    }

    /// <summary>
    /// Reads PDF bytes and emits normalized page-aware chunks.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(byte[] pdfBytes, string? sourceName = null, ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(pdfBytes);

        using var stream = new MemoryStream(pdfBytes, writable: false);
        foreach (var chunk in Read(stream, sourceName, readerOptions, pdfOptions, cancellationToken)) {
            yield return chunk;
        }
    }

    /// <summary>
    /// Converts an already loaded logical PDF model into normalized Reader chunks.
    /// </summary>
    public static IEnumerable<ReaderChunk> Read(PdfDocumentReadResult document, string sourceName = "document.pdf", ReaderOptions? readerOptions = null, ReaderPdfOptions? pdfOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(sourceName);

        var effectiveReaderOptions = readerOptions ?? new ReaderOptions();
        var effectivePdfOptions = ReaderPdfOptionsCloner.CloneOrDefault(pdfOptions);
        var source = new SourceMetadata(ReaderSource.FromName(sourceName, "document.pdf", effectiveReaderOptions));

        foreach (var chunk in Read(document, source, effectiveReaderOptions, effectivePdfOptions, applyPageRanges: true, cancellationToken)) {
            yield return chunk;
        }
    }

    private static IEnumerable<ReaderChunk> Read(PdfDocumentReadResult document, SourceMetadata source,
        ReaderOptions readerOptions, ReaderPdfOptions pdfOptions, bool applyPageRanges, CancellationToken cancellationToken,
        PdfDocument? pdf = null) =>
        WithNativeLimits(ReadCore(document, source, readerOptions, pdfOptions, applyPageRanges, cancellationToken)
            .Concat(ReadAttachmentChunks(pdf, document, source, readerOptions, pdfOptions, cancellationToken)));

    private static IEnumerable<ReaderChunk> ReadCore(PdfDocumentReadResult document, SourceMetadata source, ReaderOptions readerOptions, ReaderPdfOptions pdfOptions, bool applyPageRanges, CancellationToken cancellationToken) {
        if (readerOptions.Projection == ReaderProjection.TextAndMetadata) {
            foreach (ReaderChunk chunk in ReadTextAndMetadataChunks(applyPageRanges ? GetReaderPages(document, pdfOptions) : document.Pages,
                source, readerOptions, cancellationToken, pdfOptions.ChunkByPage)) yield return chunk;
            yield break;
        }
        int maxChars = readerOptions.MaxChars > 0 ? readerOptions.MaxChars : 8_000;
        var markdownOptions = ReaderPdfOptions.CloneMarkdownOptions(pdfOptions.MarkdownOptions) ?? ReaderPdfOptions.CreateOfficeIMOProfile().MarkdownOptions!;
        markdownOptions.IncludePageSeparators = false;
        IReadOnlyList<PdfLogicalPage> pages = applyPageRanges ? GetReaderPages(document, pdfOptions) : document.Pages;

        if (!pdfOptions.ChunkByPage) {
            string markdown = BuildMarkdown(pages, markdownOptions);
            IReadOnlyList<PdfLogicalTableExtraction> documentTableExtractions = PdfLogicalTableAnalysis.ExtractTables(pages, GetMaxTableRows(readerOptions));
            var documentTables = BuildTables(documentTableExtractions, source: source);
            var documentVisuals = BuildVisuals(pages, source: source);
            var documentFormFields = BuildFormFields(document, pages);
            var documentActions = BuildActions(document, pages, page: null, includeDocumentActions: true);
            ReaderChunkDiagnostics documentDiagnostics = BuildChunkDiagnostics(document, pages, page: null, documentTableExtractions, documentActions, new DocumentCounts(document, cancellationToken));
            foreach (var chunk in BuildChunksFromText(
                markdown,
                BuildPlainText(pages),
                source,
                readerOptions,
                page: null,
                sourceBlockIndex: 0,
                blockKind: GetChunkSourceKind(pages, "document"),
                blockAnchor: "document",
                tables: documentTables,
                visuals: documentVisuals,
                formFields: documentFormFields,
                actions: documentActions,
                diagnostics: documentDiagnostics,
                idPrefix: DocumentChunkId,
                maxChars: maxChars,
                cancellationToken: cancellationToken)) {
                yield return chunk;
            }

            yield break;
        }

        int emittedIndex = 0;
        var documentCounts = new DocumentCounts(document, cancellationToken);
        Dictionary<int, List<ReaderFormField>> formFieldsByPage = BuildFormFieldsByPage(document, cancellationToken);
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            cancellationToken.ThrowIfCancellationRequested();

            PdfLogicalPage page = pages[pageIndex];
            int selectionIndex = GetPageSelectionIndex(source, pageIndex);
            string pageOccurrence = selectionIndex.ToString("D4", CultureInfo.InvariantCulture);
            string pageAnchor = "page-" + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "-selection-" + pageOccurrence;
            string idPrefix = "pdf-page-" + page.PageNumber.ToString("D4", CultureInfo.InvariantCulture) + "-selection-" + pageOccurrence;
            string markdown = page.ExtractMarkdown(markdownOptions);
            IReadOnlyList<PdfLogicalTableExtraction> pageTableExtractions = PdfLogicalTableAnalysis.ExtractTables(page, GetMaxTableRows(readerOptions));
            var pageTables = BuildTables(pageTableExtractions, selectionIndex);
            var pageVisuals = BuildVisuals(new[] { page }, selectionIndex);
            formFieldsByPage.TryGetValue(page.PageNumber, out List<ReaderFormField>? pageFormFields);
            var pageActions = BuildActions(document, pages, page, includeDocumentActions: pageIndex == 0);
            ReaderChunkDiagnostics pageDiagnostics = BuildChunkDiagnostics(document, pages, page, pageTableExtractions, pageActions, documentCounts);
            foreach (var chunk in BuildChunksFromText(
                markdown,
                PdfDocumentReadResult.GetCanonicalPageText(page),
                source,
                readerOptions,
                page.PageNumber,
                selectionIndex,
                GetChunkSourceKind(new[] { page }, "page"),
                pageAnchor,
                pageTables,
                pageVisuals,
                pageFormFields,
                pageActions,
                pageDiagnostics,
                idPrefix,
                maxChars,
                cancellationToken,
                page.IsMissingFromSource)) {
                chunk.Location.BlockIndex = emittedIndex++;
                yield return chunk;
            }
        }

        if (emittedIndex == 0) {
            const string warning = "PDF content produced no readable logical pages.";
            yield return source.Enrich(new ReaderChunk {
                Id = "pdf-warning-0000",
                Kind = ReaderInputKind.Pdf,
                Location = new ReaderLocation {
                    Path = source.Path,
                    BlockIndex = 0,
                    SourceBlockKind = "warning"
                },
                Text = warning,
                Diagnostics = BuildChunkDiagnostics(document, pages, page: null, Array.Empty<PdfLogicalTableExtraction>(), actions: null, documentCounts),
                Warnings = new[] { warning }
            }, readerOptions.ComputeHashes);
        }
    }

    private static IReadOnlyList<PdfLogicalPage> GetReaderPages(PdfDocumentReadResult document, ReaderPdfOptions options) {
        return document.ProjectPages(
            options.LoadOptions.PageSelector,
            nameof(ReaderPdfOptions.LoadOptions)).Pages;
    }

    private static string BuildMarkdown(IReadOnlyList<PdfLogicalPage> pages, PdfLogicalMarkdownOptions markdownOptions, ICollection<int>? pageEnds = null) {
        if (pages.Count == 0) {
            return string.Empty;
        }

        // Rendered together, so a note that goes on over several pages is one footnote.
        return PdfLogicalMarkdownExtensions.RenderPages(pages, markdownOptions, pageEnds);
    }

    private static ReaderChunkDiagnostics BuildChunkDiagnostics(PdfDocumentReadResult document, IReadOnlyList<PdfLogicalPage> selectedPages, PdfLogicalPage? page, IReadOnlyList<PdfLogicalTableExtraction> tableExtractions, IReadOnlyList<ReaderActionSummary>? actions, DocumentCounts documentCounts) {
        IReadOnlyList<PdfLogicalPage> scope = page is null ? selectedPages : new[] { page };
        PdfDocumentSecurityInfo security = document.Catalog.Security;
        bool hasScopedOpenAction = GetScopedOpenAction(document.Catalog.OpenAction, scope) is not null;
        int selectedCatalogActionCount = GetScopedCatalogActions(document).Count;
        int selectedPageActionCount = CountPageActions(scope);
        int selectedAnnotationActionCount = CountAnnotationActions(scope);
        int imageCount = CountImages(scope);
        int imageGeometryCount = CountImageGeometry(scope);
        int imageNonAxisAlignedCount = CountNonAxisAlignedImages(scope);
        int selectedFormWidgetCount = CountFormWidgets(scope);
        int selectedFormWidgetAppearanceStateCount = CountFormWidgetAppearanceStates(scope);
        TableDiagnosticSummary tableSummary = SummarizeTables(tableExtractions);
        ActionDiagnosticSummary actionSummary = SummarizeActions(actions, document.Catalog.CatalogActions);
        PdfTaggedContentInfo? taggedContent = document.Catalog.TaggedContent;
        PdfOptionalContentProperties? optionalContent = document.Catalog.OptionalContent;
        return new ReaderChunkDiagnostics {
            SourceKind = "pdf",
            PageCount = document.PageCount,
            SelectedPageCount = selectedPages.Count,
            PageNumber = page?.PageNumber,
            TableCount = tableExtractions.Count,
            TableGeometryCount = tableSummary.GeometryCount,
            TableGeometryCoverage = GetCoverage(tableSummary.GeometryCount, tableExtractions.Count),
            MinTableConfidence = tableSummary.MinConfidence,
            AverageTableConfidence = tableSummary.AverageConfidence,
            LowConfidenceTableCount = tableSummary.LowConfidenceCount,
            NumericTableColumnCount = tableSummary.NumericColumnCount,
            UnnamedTableColumnCount = tableSummary.UnnamedColumnCount,
            MissingTableCellCount = tableSummary.MissingCellCount,
            ImageCount = imageCount,
            ImageGeometryCount = imageGeometryCount,
            ImageGeometryCoverage = GetCoverage(imageGeometryCount, imageCount),
            ImageNonAxisAlignedCount = imageNonAxisAlignedCount,
            ImageNonAxisAlignedCoverage = GetCoverage(imageNonAxisAlignedCount, imageGeometryCount),
            LinkCount = CountLinks(scope),
            HasXmpMetadata = document.Catalog.XmpMetadata != null,
            OutputIntentCount = document.Catalog.OutputIntents.Count,
            AttachmentCount = document.Catalog.Attachments.Count,
            HasTaggedContent = taggedContent != null,
            TaggedStructureElementCount = taggedContent?.StructureElementCount ?? 0,
            TaggedMarkedContentReferenceCount = taggedContent?.MarkedContentReferenceCount ?? 0,
            OptionalContentGroupCount = optionalContent?.GroupCount ?? 0,
            OptionalContentInitiallyHiddenCount = documentCounts.HiddenOptionalContentGroups,
            OptionalContentLockedCount = documentCounts.LockedOptionalContentGroups,
            HasOpenAction = hasScopedOpenAction,
            HasCatalogActions = selectedCatalogActionCount > 0,
            HasPageActions = selectedPageActionCount > 0,
            HasAnnotationActions = selectedAnnotationActionCount > 0,
            HasActiveContent = selectedCatalogActionCount > 0 || selectedPageActionCount > 0 || selectedAnnotationActionCount > 0,
            PotentiallyUnsafeActionCount = actionSummary.PotentiallyUnsafeCount,
            JavaScriptActionCount = actionSummary.JavaScriptCount,
            LaunchActionCount = actionSummary.LaunchCount,
            SubmitFormActionCount = actionSummary.SubmitFormCount,
            ImportDataActionCount = actionSummary.ImportDataCount,
            CatalogActionCount = selectedCatalogActionCount,
            PageActionCount = documentCounts.PageActions,
            SelectedPageActionCount = selectedPageActionCount,
            AnnotationActionCount = documentCounts.AnnotationActions,
            SelectedAnnotationActionCount = selectedAnnotationActionCount,
            FormFieldCount = document.Catalog.FormFields.Count,
            FormWidgetCount = document.FormWidgets.Count,
            SelectedFormWidgetCount = selectedFormWidgetCount,
            SelectedFormWidgetAppearanceStateCount = selectedFormWidgetAppearanceStateCount,
            SelectedFormWidgetAppearanceStateCoverage = GetCoverage(selectedFormWidgetAppearanceStateCount, selectedFormWidgetCount),
            SelectedFormWidgetNormalAppearanceStateCount = CountFormWidgetNormalAppearanceStates(scope),
            HasSecurityState = document.Catalog.HasSecurityState,
            HasEncryption = security.HasEncryption,
            HasSignatures = security.HasSignatures,
            HasIncrementalUpdates = security.HasIncrementalUpdates,
            RevisionCount = security.RevisionCount,
            RequiresAppendOnlyMutation = security.RequiresAppendOnlyMutation
        };
    }

    /// <summary>What the diagnostics of every page say about the whole document, counted once.</summary>
    private sealed class DocumentCounts {
        internal DocumentCounts(PdfDocumentReadResult document, CancellationToken cancellationToken) {
            PageActions = document.PageActionCount;
            foreach (PdfLogicalPage page in document.Pages) {
                cancellationToken.ThrowIfCancellationRequested();
                AnnotationActions += CountAnnotationActions(new[] { page });
            }
            HiddenOptionalContentGroups = CountInitiallyHiddenOptionalContentGroups(document.Catalog.OptionalContent);
            LockedOptionalContentGroups = CountLockedOptionalContentGroups(document.Catalog.OptionalContent);
        }

        internal int PageActions { get; }
        internal int AnnotationActions { get; }
        internal int HiddenOptionalContentGroups { get; }
        internal int LockedOptionalContentGroups { get; }
    }

    private static int CountInitiallyHiddenOptionalContentGroups(PdfOptionalContentProperties? optionalContent) {
        if (optionalContent == null) {
            return 0;
        }

        int count = 0;
        for (int i = 0; i < optionalContent.Groups.Count; i++) {
            if (optionalContent.Groups[i].IsInitiallyVisible == false) {
                count++;
            }
        }

        return count;
    }

    private static int CountLockedOptionalContentGroups(PdfOptionalContentProperties? optionalContent) {
        if (optionalContent == null) {
            return 0;
        }

        int count = 0;
        for (int i = 0; i < optionalContent.Groups.Count; i++) {
            if (optionalContent.Groups[i].IsLocked == true) {
                count++;
            }
        }

        return count;
    }

    private readonly struct ActionDiagnosticSummary {
        public ActionDiagnosticSummary(int potentiallyUnsafeCount, int javaScriptCount, int launchCount, int submitFormCount, int importDataCount) {
            PotentiallyUnsafeCount = potentiallyUnsafeCount;
            JavaScriptCount = javaScriptCount;
            LaunchCount = launchCount;
            SubmitFormCount = submitFormCount;
            ImportDataCount = importDataCount;
        }

        public int PotentiallyUnsafeCount { get; }

        public int JavaScriptCount { get; }

        public int LaunchCount { get; }

        public int SubmitFormCount { get; }

        public int ImportDataCount { get; }
    }

    private static ActionDiagnosticSummary SummarizeActions(IReadOnlyList<ReaderActionSummary>? actions, IReadOnlyList<PdfCatalogAction> catalogActions) {
        if ((actions == null || actions.Count == 0) && catalogActions.Count == 0) {
            return new ActionDiagnosticSummary(0, 0, 0, 0, 0);
        }

        int potentiallyUnsafeCount = 0;
        int javaScriptCount = 0;
        int launchCount = 0;
        int submitFormCount = 0;
        int importDataCount = 0;
        if (actions != null) {
            for (int i = 0; i < actions.Count; i++) {
                ReaderActionSummary action = actions[i];
                if (action.Scope == ReaderActionScope.Catalog) {
                    continue;
                }

                CountActionType(action.ActionType, action.IsPotentiallyUnsafe);
            }
        }

        for (int i = 0; i < catalogActions.Count; i++) {
            PdfCatalogAction action = catalogActions[i];
            CountActionType(action.ActionType, IsPotentiallyUnsafeActionType(action.ActionType));
        }

        return new ActionDiagnosticSummary(potentiallyUnsafeCount, javaScriptCount, launchCount, submitFormCount, importDataCount);

        void CountActionType(string actionType, bool isPotentiallyUnsafe) {
            if (isPotentiallyUnsafe) {
                potentiallyUnsafeCount++;
            }

            if (string.Equals(actionType, "JavaScript", StringComparison.Ordinal)) {
                javaScriptCount++;
            } else if (string.Equals(actionType, "Launch", StringComparison.Ordinal)) {
                launchCount++;
            } else if (string.Equals(actionType, "SubmitForm", StringComparison.Ordinal)) {
                submitFormCount++;
            } else if (string.Equals(actionType, "ImportData", StringComparison.Ordinal)) {
                importDataCount++;
            }
        }
    }

    private readonly struct TableDiagnosticSummary {
        public TableDiagnosticSummary(int geometryCount, double? minConfidence, double? averageConfidence, int lowConfidenceCount, int numericColumnCount, int unnamedColumnCount, int missingCellCount) {
            GeometryCount = geometryCount;
            MinConfidence = minConfidence;
            AverageConfidence = averageConfidence;
            LowConfidenceCount = lowConfidenceCount;
            NumericColumnCount = numericColumnCount;
            UnnamedColumnCount = unnamedColumnCount;
            MissingCellCount = missingCellCount;
        }

        public int GeometryCount { get; }

        public double? MinConfidence { get; }

        public double? AverageConfidence { get; }

        public int LowConfidenceCount { get; }

        public int NumericColumnCount { get; }

        public int UnnamedColumnCount { get; }

        public int MissingCellCount { get; }
    }

    private static TableDiagnosticSummary SummarizeTables(IReadOnlyList<PdfLogicalTableExtraction> tables) {
        if (tables.Count == 0) {
            return new TableDiagnosticSummary(0, null, null, 0, 0, 0, 0);
        }

        int geometryCount = 0;
        int lowConfidenceCount = 0;
        int numericColumnCount = 0;
        int unnamedColumnCount = 0;
        int missingCellCount = 0;
        double minConfidence = double.MaxValue;
        double totalConfidence = 0D;
        for (int i = 0; i < tables.Count; i++) {
            PdfLogicalTableData data = tables[i].Data;
            PdfLogicalTableDiagnostics diagnostics = data.Diagnostics;
            if (diagnostics.HasGeometry) {
                geometryCount++;
            }

            double confidence = diagnostics.Confidence;
            if (confidence < HighConfidenceTableThreshold) {
                lowConfidenceCount++;
            }

            if (confidence < minConfidence) {
                minConfidence = confidence;
            }

            totalConfidence += confidence;

            missingCellCount += diagnostics.MissingCellCount;
            for (int profileIndex = 0; profileIndex < data.ColumnProfiles.Count; profileIndex++) {
                PdfLogicalTableColumnProfile profile = data.ColumnProfiles[profileIndex];
                if (profile.IsNumeric) {
                    numericColumnCount++;
                }

                if (IsUnnamedColumn(profile.Name)) {
                    unnamedColumnCount++;
                }
            }
        }

        return new TableDiagnosticSummary(
            geometryCount,
            minConfidence,
            totalConfidence / tables.Count,
            lowConfidenceCount,
            numericColumnCount,
            unnamedColumnCount,
            missingCellCount);
    }

    private static bool IsUnnamedColumn(string? name) => string.IsNullOrWhiteSpace(name);

    private static double GetCoverage(int countWithSignal, int totalCount) {
        return totalCount == 0 ? 0D : (double)countWithSignal / totalCount;
    }

    private static int CountImageGeometry(IReadOnlyList<PdfLogicalPage> pages) {
        int count = 0;
        for (int i = 0; i < pages.Count; i++) {
            IReadOnlyList<PdfLogicalImage> images = pages[i].Images;
            for (int j = 0; j < images.Count; j++) {
                if (images[j].PrimaryPlacement is not null) {
                    count++;
                }
            }
        }

        return count;
    }

    private static int CountNonAxisAlignedImages(IReadOnlyList<PdfLogicalPage> pages) {
        int count = 0;
        for (int i = 0; i < pages.Count; i++) {
            IReadOnlyList<PdfLogicalImage> images = pages[i].Images;
            for (int j = 0; j < images.Count; j++) {
                PdfImagePlacement? placement = images[j].PrimaryPlacement;
                if (placement is not null && !placement.IsAxisAligned) {
                    count++;
                }
            }
        }

        return count;
    }

    private static int CountImages(IReadOnlyList<PdfLogicalPage> pages) {
        int count = 0;
        for (int i = 0; i < pages.Count; i++) {
            count += pages[i].Images.Count;
        }

        return count;
    }

    private static int CountLinks(IReadOnlyList<PdfLogicalPage> pages) {
        int count = 0;
        for (int i = 0; i < pages.Count; i++) {
            count += pages[i].Links.Count;
        }

        return count;
    }

    private static int CountPageActions(IReadOnlyList<PdfLogicalPage> pages) {
        int count = 0;
        for (int i = 0; i < pages.Count; i++) {
            count += pages[i].PageActionCount;
        }

        return count;
    }

    private static int CountAnnotationActions(IReadOnlyList<PdfLogicalPage> pages) {
        int count = 0;
        for (int i = 0; i < pages.Count; i++) {
            IReadOnlyList<PdfAnnotation> annotations = pages[i].Annotations;
            for (int j = 0; j < annotations.Count; j++) {
                PdfAnnotation annotation = annotations[j];
                if (annotation.HasAction) {
                    count++;
                }

                count += annotation.AdditionalActions.Count;
                count += annotation.ChainedActions.Count;
            }
        }

        return count;
    }

    private static int CountFormWidgets(IReadOnlyList<PdfLogicalPage> pages) {
        int count = 0;
        for (int i = 0; i < pages.Count; i++) {
            count += pages[i].FormWidgets.Count;
        }

        return count;
    }

    private static int CountFormWidgetAppearanceStates(IReadOnlyList<PdfLogicalPage> pages) {
        int count = 0;
        for (int i = 0; i < pages.Count; i++) {
            IReadOnlyList<PdfLogicalFormWidget> widgets = pages[i].FormWidgets;
            for (int j = 0; j < widgets.Count; j++) {
                if (!string.IsNullOrEmpty(widgets[j].AppearanceState)) {
                    count++;
                }
            }
        }

        return count;
    }

    private static int CountFormWidgetNormalAppearanceStates(IReadOnlyList<PdfLogicalPage> pages) {
        int count = 0;
        for (int i = 0; i < pages.Count; i++) {
            IReadOnlyList<PdfLogicalFormWidget> widgets = pages[i].FormWidgets;
            for (int j = 0; j < widgets.Count; j++) {
                count += widgets[j].NormalAppearanceStateCount;
            }
        }

        return count;
    }

    private static IReadOnlyList<ReaderFormField>? BuildFormFields(PdfDocumentReadResult document, IReadOnlyList<PdfLogicalPage> selectedPages) {
        if (document.Catalog.FormFields.Count == 0) return null;

        var pageNumbers = new HashSet<int>(selectedPages.Select(static page => page.PageNumber));
        var result = new List<ReaderFormField>();
        foreach (PdfFormField field in document.Catalog.FormFields) {
            PdfFormWidget[] widgets = field.Widgets.Where(widget => widget.PageNumber is int number && pageNumbers.Contains(number)).ToArray();
            if (widgets.Length > 0) result.Add(BuildFormField(field, widgets));
        }
        return result.Count == 0 ? null : result.AsReadOnly();
    }

    /// <summary>Groups the fields by the pages that show them. A field lists only its widgets on the page.</summary>
    private static Dictionary<int, List<ReaderFormField>> BuildFormFieldsByPage(PdfDocumentReadResult document, CancellationToken cancellationToken) {
        var result = new Dictionary<int, List<ReaderFormField>>();
        foreach (PdfFormField field in document.Catalog.FormFields) {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (IGrouping<int, PdfFormWidget> widgets in field.Widgets.Where(static widget => widget.PageNumber.HasValue).GroupBy(static widget => widget.PageNumber!.Value)) {
                if (!result.TryGetValue(widgets.Key, out List<ReaderFormField>? fields)) result.Add(widgets.Key, fields = new());
                fields.Add(BuildFormField(field, widgets.ToArray()));
            }
        }
        return result;
    }

    private static ReaderFormField BuildFormField(PdfFormField field, IReadOnlyList<PdfFormWidget> widgets) {
        return new ReaderFormField {
            Name = field.Name,
            PartialName = field.PartialName,
            AlternateName = field.AlternateName,
            MappingName = field.MappingName,
            FieldType = field.FieldType,
            Kind = ToReaderFormFieldKind(field.Kind),
            Value = field.IsPassword ? null : field.Value,
            Values = field.IsPassword ? Array.Empty<string>() : field.Values,
            DefaultValue = field.IsPassword ? null : field.DefaultValue,
            DefaultValues = field.IsPassword ? Array.Empty<string>() : field.DefaultValues,
            MaxLength = field.MaxLength,
            IsReadOnly = field.IsReadOnly,
            IsRequired = field.IsRequired,
            IsNoExport = field.IsNoExport,
            IsMultiline = field.IsMultiline,
            IsPassword = field.IsPassword,
            IsComb = field.IsComb,
            OptionCount = field.OptionCount,
            SelectedOptionCount = field.SelectedOptionCount,
            WidgetCount = widgets.Count,
            PageNumbers = GetWidgetPageNumbers(widgets),
            Widgets = BuildFormWidgets(widgets)
        };
    }

    private static IReadOnlyList<int> GetWidgetPageNumbers(IReadOnlyList<PdfFormWidget> widgets) =>
        Array.AsReadOnly(widgets.Where(static widget => widget.PageNumber.HasValue).Select(static widget => widget.PageNumber!.Value).Distinct().ToArray());

    private static IReadOnlyList<ReaderFormWidget> BuildFormWidgets(IReadOnlyList<PdfFormWidget> widgets) {
        if (widgets.Count == 0) return Array.Empty<ReaderFormWidget>();

        var result = new ReaderFormWidget[widgets.Count];
        for (int i = 0; i < widgets.Count; i++) {
            PdfFormWidget widget = widgets[i];
            result[i] = new ReaderFormWidget {
                FieldName = widget.FieldName,
                PageNumber = widget.PageNumber,
                X1 = widget.X1,
                Y1 = widget.Y1,
                X2 = widget.X2,
                Y2 = widget.Y2,
                Width = widget.Width,
                Height = widget.Height,
                AppearanceState = widget.AppearanceState,
                IsHidden = widget.IsHidden,
                IsPrint = widget.IsPrint,
                IsReadOnly = widget.IsReadOnly,
                NormalAppearanceStateCount = widget.NormalAppearanceStateCount,
                NormalAppearanceStates = widget.NormalAppearanceStates
            };
        }

        return Array.AsReadOnly(result);
    }

    private static ReaderFormFieldKind ToReaderFormFieldKind(PdfFormFieldKind kind) {
        switch (kind) {
            case PdfFormFieldKind.Text:
                return ReaderFormFieldKind.Text;
            case PdfFormFieldKind.Button:
                return ReaderFormFieldKind.Button;
            case PdfFormFieldKind.Choice:
                return ReaderFormFieldKind.Choice;
            case PdfFormFieldKind.Signature:
                return ReaderFormFieldKind.Signature;
            default:
                return ReaderFormFieldKind.Unknown;
        }
    }

    private static IReadOnlyList<TextPart> SplitText(string text, int maxChars) {
        if (string.IsNullOrWhiteSpace(text)) return Array.Empty<TextPart>();
        if (maxChars <= 0 || text.Length <= maxChars) return new[] { new TextPart(text.Trim(), null) };

        var parts = new List<TextPart>();
        int index = 0;
        while (index < text.Length) {
            int take = DocumentReaderEngine.GetAdapterCutLength(text, index, maxChars);
            if (take < text.Length - index) {
                int splitAt = FindSplit(text, index, take);
                if (splitAt > index) take = splitAt - index;
            }

            string segment = text.Substring(index, take).Trim();
            if (segment.Length > 0) {
                parts.Add(new TextPart(segment, new[] { "PDF content was split due to MaxChars." }));
            }

            index += take;
            while (index < text.Length && char.IsWhiteSpace(text[index])) {
                index++;
            }
        }

        return parts;
    }

    private static int FindSplit(string text, int index, int take) {
        for (int i = Math.Min(text.Length, index + take) - 1; i > index; i--) {
            char ch = text[i];
            if (ch == '\n' || ch == '\r' || char.IsWhiteSpace(ch)) {
                return i;
            }
        }

        return -1;
    }

    private static int GetMaxTableRows(ReaderOptions readerOptions) {
        return readerOptions.MaxTableRows > 0 ? readerOptions.MaxTableRows : 0;
    }

    private static IReadOnlyList<ReaderTable>? BuildTables(IReadOnlyList<PdfLogicalTableExtraction> tables, int? pageSelectionIndex = null, SourceMetadata? source = null) {
        if (tables.Count == 0) return null;

        var result = new List<ReaderTable>(tables.Count);
        for (int i = 0; i < tables.Count; i++) {
            PdfLogicalTableExtraction table = tables[i];
            PdfLogicalTableData data = table.Data;
            int selectionIndex = pageSelectionIndex ?? GetPageSelectionIndex(source, table.PageIndex);

            result.Add(new ReaderTable {
                Kind = table.DetectionKind,
                Location = new ReaderLocation {
                    PageNumber = table.PageNumber,
                    TableIndex = table.TableIndex,
                    SourceBlockIndex = selectionIndex,
                    SourceBlockKind = "table",
                    BlockAnchor = "page-" + table.PageNumber.ToString(CultureInfo.InvariantCulture)
                        + "-selection-" + selectionIndex.ToString("D4", CultureInfo.InvariantCulture)
                        + "-table-" + table.TableIndex.ToString(CultureInfo.InvariantCulture)
                },
                Columns = data.Columns,
                GeneratedColumns = ReaderTable.FindGeneratedColumns(data.Columns, column => !string.IsNullOrWhiteSpace(data.Columns[column])),
                ColumnProfiles = BuildColumnProfiles(data),
                Diagnostics = BuildTableDiagnostics(data.Diagnostics),
                Rows = data.Rows,
                MergedCells = ReaderTableMergedCells.Create(data.CellSpans.Select(static span =>
                    (span.Row + 1, span.Column, span.RowSpan, span.ColumnSpan)), 1, data.Columns, data.Rows),
                TotalRowCount = data.TotalRowCount,
                Truncated = data.Truncated
            });
        }

        return result;
    }

    private static ReaderTableDiagnostics BuildTableDiagnostics(PdfLogicalTableDiagnostics source) {
        return new ReaderTableDiagnostics {
            Confidence = source.Confidence,
            SchemaConfidence = source.SchemaConfidence,
            CellCompleteness = source.CellCompleteness,
            ColumnGeometryConfidence = source.ColumnGeometryConfidence,
            SourceRowCount = source.SourceRowCount,
            ExpectedCellCount = source.ExpectedCellCount,
            FilledCellCount = source.FilledCellCount,
            MissingCellCount = source.MissingCellCount,
            XStart = source.XStart,
            XEnd = source.XEnd,
            YTop = source.YTop,
            YBottom = source.YBottom,
            Width = source.Width,
            Height = source.Height,
            HasGeometry = source.HasGeometry
        };
    }

    private static IReadOnlyList<ReaderTableColumnProfile> BuildColumnProfiles(PdfLogicalTableData data) {
        if (data.ColumnProfiles.Count == 0) {
            return Array.Empty<ReaderTableColumnProfile>();
        }

        var profiles = new ReaderTableColumnProfile[data.ColumnProfiles.Count];
        for (int i = 0; i < data.ColumnProfiles.Count; i++) {
            PdfLogicalTableColumnProfile source = data.ColumnProfiles[i];
            profiles[i] = new ReaderTableColumnProfile {
                Index = source.Index,
                Name = source.Name,
                Kind = ToReaderTableColumnKind(source.Kind),
                NonEmptyCellCount = source.NonEmptyCellCount,
                NumericCellCount = source.NumericCellCount,
                Confidence = source.Confidence
            };
        }

        return Array.AsReadOnly(profiles);
    }

    private static ReaderTableColumnKind ToReaderTableColumnKind(PdfLogicalTableColumnKind kind) {
        switch (kind) {
            case PdfLogicalTableColumnKind.Empty:
                return ReaderTableColumnKind.Empty;
            case PdfLogicalTableColumnKind.Numeric:
                return ReaderTableColumnKind.Numeric;
            case PdfLogicalTableColumnKind.Text:
                return ReaderTableColumnKind.Text;
            case PdfLogicalTableColumnKind.Mixed:
                return ReaderTableColumnKind.Mixed;
            default:
                return ReaderTableColumnKind.Mixed;
        }
    }

    private static PdfDocumentReadResult LoadDocument(PdfDocument document, ReaderOptions readerOptions, ReaderPdfOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        return WithNativeLimits(() => document.Read(GetEffectiveReadOptions(readerOptions, options), cancellationToken));
    }

    private static PdfLoadOptions? CreatePdfLoadOptions(ReaderOptions options, ReaderPdfOptions pdfOptions) {
        PdfLoadOptions source = pdfOptions.LoadOptions;
        long inputLimit = options.MaxInputBytes.HasValue
            ? Math.Min(options.MaxInputBytes.Value, source.Limits.MaxInputBytes)
            : source.Limits.MaxInputBytes;
        return source.Snapshot(inputLimit, options.OpenPassword);
    }

    private static PdfDocument OpenReaderPdf(Stream stream, ReaderOptions options, ReaderPdfOptions pdfOptions, CancellationToken cancellationToken) {
        try {
            PdfLoadOptions? readOptions = CreatePdfLoadOptions(options, pdfOptions);
            return ReaderInputLimits.TryGetOwnedSnapshotMemory(stream, out ReadOnlyMemory<byte> ownedBytes)
                ? PdfDocument.LoadOwned(ownedBytes, readOptions, cancellationToken)
                : PdfDocument.Load(stream, readOptions, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf) {
            throw TranslateNativeLimit(exception);
        }
    }

    private static void MeasurePdf(SourceMetadata source, Stream stream, PdfDocument document, bool computeHash) {
        PdfArtifactInfo artifact = document.Pipeline.Output!;
        source.Length = artifact.Length;
        // The document hashes its bytes on demand, so take the hash of this read when there is one.
        if (computeHash) source.SourceHash ??= ReaderReadScope.KnownHash(stream) ?? artifact.Sha256;
    }

    /// <summary>The source, with what the page selection and the scan review found.</summary>
    internal sealed class SourceMetadata : ReaderSource {
        internal SourceMetadata() { }
        internal SourceMetadata(ReaderSource source) : base(source) { }

        internal IReadOnlyList<int>? ProjectedPageSelectionIndexes { get; set; }
        internal bool HasLeanOcrReviewEvidence { get; set; }
    }

    private sealed class TextPart {
        public TextPart(string text, IReadOnlyList<string>? warnings) {
            Text = text;
            Warnings = warnings;
        }

        public string Text { get; }
        public IReadOnlyList<string>? Warnings { get; }
    }
}
