using OfficeIMO.Ocr;
using OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Ocr;

/// <summary>PDF-specific rendering and native-text merge orchestration over an engine-neutral OCR provider.</summary>
internal static partial class PdfOcr {
    internal static async Task<PdfOcrMergeResult> RecognizeAndMergeAsync(
        byte[] pdf,
        IOcrEngine engine,
        PdfOcrMergeOptions? options = null,
        PdfLoadOptions? readOptions = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(pdf, nameof(pdf));
        Guard.NotNull(engine, nameof(engine));
        OcrEngineExecution engineExecution = OcrEngineRunner.CreateExecution(engine);
        EnsurePngSupport(engineExecution.Capabilities);
        PdfOcrMergeOptions effectiveOptions = options?.Clone() ?? new PdfOcrMergeOptions();
        effectiveOptions.Validate();
        PdfLoadOptions semanticOptions = effectiveOptions.ReadOptions;
        PdfReadDocument readDocument = PdfReadDocument.Open(pdf, readOptions, cancellationToken);
        PdfReadDocument overlapReadDocument = readOptions?.IncludeArtifactText == true
            ? readDocument
            : PdfReadDocument.Open(pdf, PdfLoadOptions.WithArtifactText(readOptions), cancellationToken);
        IReadOnlyList<int> selectedPages = effectiveOptions.GetSelectedPages(readDocument.Pages.Count);

        PdfDocumentReadResult logical = PdfDocumentReadEngine.Read(
            readDocument,
            semanticOptions,
            out IReadOnlyList<PdfUnderstandingPageResult> pageAnalyses,
            cancellationToken);
        RecognizedPages recognized = await RecognizePagesAsync(
            readDocument, overlapReadDocument, logical, selectedPages,
            engineExecution, effectiveOptions, cancellationToken).ConfigureAwait(false);
        PdfOcrMergeResult result = BuildMergedResult(readDocument, logical, pageAnalyses, recognized.Pages, effectiveOptions, cancellationToken);
        return recognized.FirstFailure == null ? result
            : throw new PdfOcrIncompleteException(result, recognized.Failures, recognized.FirstFailure);
    }

    private static PdfOcrMergeResult BuildMergedResult(
        PdfReadDocument readDocument,
        PdfDocumentReadResult logical,
        IReadOnlyList<PdfUnderstandingPageResult> pageAnalyses,
        IReadOnlyList<PdfOcrPageMergeResult> mergedPages,
        PdfOcrMergeOptions effectiveOptions,
        CancellationToken cancellationToken) {
        PdfTextLayoutOptions layoutOptions = effectiveOptions.ReadOptions.LayoutOptions;
        PdfUnderstandingPipelineOptions pipelineOptions = PdfUnderstandingPipelineOptions.Resolve(effectiveOptions.ReadOptions.Pipeline);
        var reducedLayouts = new Dictionary<PdfOcrPageMergeResult, PdfOcrReducedLayout>();
        PdfDocumentReadResult enriched = PdfOcrLogicalDocumentBuilder.Build(
            readDocument,
            logical,
            pageAnalyses,
            mergedPages,
            layoutOptions,
            pipelineOptions,
            cancellationToken,
            effectiveOptions.ReconstructLayout,
            reducedLayouts);
        var canonicalTextByPage = new Dictionary<int, Queue<string>>();
        for (int pageIndex = 0; pageIndex < enriched.Pages.Count; pageIndex++) {
            PdfLogicalPage page = enriched.Pages[pageIndex];
            if (!canonicalTextByPage.TryGetValue(page.PageNumber, out Queue<string>? texts)) {
                texts = new Queue<string>();
                canonicalTextByPage.Add(page.PageNumber, texts);
            }
            texts.Enqueue(PdfDocumentReadResult.GetCanonicalPageText(page));
        }
        var canonicalPages = new PdfOcrPageMergeResult[mergedPages.Count];
        for (int pageIndex = 0; pageIndex < mergedPages.Count; pageIndex++) {
            PdfOcrPageMergeResult page = mergedPages[pageIndex];
            string text = canonicalTextByPage.TryGetValue(page.PageNumber, out Queue<string>? texts) && texts.Count > 0
                ? texts.Dequeue()
                : string.Empty;
            string? diagnostic = null;
            if (reducedLayouts.TryGetValue(page, out PdfOcrReducedLayout? reduced)) {
                if (reduced.LacksDocumentStructure) {
                    diagnostic = "ocr-layout-limit: The page has no structure from the other pages of the document because " + reduced.LimitName + " was reached.";
                } else if (reduced.HasProviderLayout) {
                    diagnostic = "ocr-layout-limit: The page follows the lines of the provider because " + reduced.LimitName + " was reached.";
                } else {
                    diagnostic = "ocr-layout-limit: The recognized words are in the words and the text of the page, but not in its layout, because " + reduced.LimitName + " was reached.";
                    text = string.Join(Environment.NewLine, new[] { text }.Concat(PdfOcrLogicalDocumentBuilder
                        .BuildTextLines(page.Words, layoutOptions.ReadingDirection, cancellationToken).Select(static line => line.Text))
                        .Where(static line => line.Length > 0));
                }
            }
            canonicalPages[pageIndex] = page.WithCanonicalText(text, effectiveOptions.MaxMergedTextCharactersPerPage, diagnostic);
        }
        return new PdfOcrMergeResult(logical, enriched, Array.AsReadOnly(canonicalPages));
    }

    private static ProjectedOcrResult ProjectResult(
        OcrResult result,
        OcrRequest request,
        string engineId,
        PdfOcrMergeOptions options,
        CancellationToken cancellationToken,
        PreparedPage? prepared = null) {
        IReadOnlyList<OcrDiagnostic> returnedDiagnostics = result.Diagnostics ?? Array.Empty<OcrDiagnostic>();
        if (result.OmittedDiagnosticCount > 0 || returnedDiagnostics.Count > options.MaxDiagnosticsPerPage) {
            throw PdfReadLimit.Exceeded(nameof(options.MaxDiagnosticsPerPage), options.MaxDiagnosticsPerPage, (long)returnedDiagnostics.Count + result.OmittedDiagnosticCount);
        }
        var diagnostics = new List<string>(returnedDiagnostics.Count);
        long returnedDiagnosticCharacters = 0;
        for (int diagnosticIndex = 0; diagnosticIndex < returnedDiagnostics.Count; diagnosticIndex++) {
            OcrDiagnostic diagnostic = returnedDiagnostics[diagnosticIndex];
            if (diagnostic == null) continue;
            string code = diagnostic.Code ?? string.Empty;
            string message = diagnostic.Message ?? string.Empty;
            returnedDiagnosticCharacters = AddCharacters(
                returnedDiagnosticCharacters,
                code.Length,
                options.MaxDiagnosticCharactersPerPage, nameof(options.MaxDiagnosticCharactersPerPage));
            bool hasCode = !string.IsNullOrWhiteSpace(code);
            returnedDiagnosticCharacters = AddCharacters(
                returnedDiagnosticCharacters,
                message.Length,
                options.MaxDiagnosticCharactersPerPage, nameof(options.MaxDiagnosticCharactersPerPage));
            if (hasCode) {
                returnedDiagnosticCharacters = AddCharacters(
                    returnedDiagnosticCharacters,
                    2,
                    options.MaxDiagnosticCharactersPerPage, nameof(options.MaxDiagnosticCharactersPerPage));
            }
            diagnostics.Add(hasCode ? code + ": " + message : message);
        }

        string returnedText = result.Text ?? string.Empty;
        EnsureCharacters(new[] { returnedText }, options.MaxOcrTextCharactersPerPage, nameof(options.MaxOcrTextCharactersPerPage));
        IReadOnlyList<OcrTextSpan> returnedSpans = result.Spans ?? Array.Empty<OcrTextSpan>();
        if (result.OmittedSpanCount > 0 || returnedSpans.Count > options.MaxOcrSpansPerPage) {
            throw PdfReadLimit.Exceeded(nameof(options.MaxOcrSpansPerPage), options.MaxOcrSpansPerPage, (long)returnedSpans.Count + result.OmittedSpanCount);
        }
        OcrTextSpan[] spans = returnedSpans
            .Where(static span => span != null)
            .OrderBy(static span => span.Sequence)
            .ToArray();
        OcrTextSpan[] selected = spans.Where(static span => span.Level == OcrTextSpanLevel.Word).ToArray();
        if (selected.Length == 0 && options.UseLineSpansWhenWordsUnavailable) {
            selected = spans.Where(static span => span.Level == OcrTextSpanLevel.Line).ToArray();
        }
        if (selected.Length > options.MaxOcrWordsPerPage) {
            throw PdfReadLimit.Exceeded(nameof(options.MaxOcrWordsPerPage), options.MaxOcrWordsPerPage, selected.Length);
        }

        var words = new List<ProjectedOcrWord>(selected.Length);
        long inspectedSpanCharacters = 0;
        long inspectedHierarchyCharacters = 0;
        bool usedFallbackConfidence = false;
        bool discardedHierarchyId = false;
        // A page can have thousands of such spans, so they are counted instead of filling the diagnostics.
        int unplaced = 0, outsideSource = 0, invalidConfidence = 0;
        for (int index = 0; index < selected.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            OcrTextSpan span = selected[index];
            string spanText = span.Text ?? string.Empty;
            inspectedSpanCharacters = AddCharacters(
                inspectedSpanCharacters,
                spanText.Length,
                options.MaxOcrTextCharactersPerPage, nameof(options.MaxOcrTextCharactersPerPage));
            if (string.IsNullOrWhiteSpace(spanText)) continue;
            if (span.PageNumber.HasValue && span.PageNumber.Value != request.PageNumber && span.PageNumber.Value != 1) continue;
            if (span.Region == null || !TryConvertRegion(span.Region, span.CoordinateUnit, request, out double x, out double y, out double width, out double height)) {
                unplaced++;
                continue;
            }
            PdfLogicalVisualBounds? recognitionBounds = prepared?.HasGeometryTransform == true
                ? new PdfLogicalVisualBounds(x, y, x + width, y + height) : null;
            PdfSelectionQuad geometry = MapWordGeometry(x, y, width, height, prepared);
            if (prepared != null && (geometry.Left < -0.01D || geometry.Top < -0.01D ||
                    geometry.Right > prepared.SourceWidth + 0.01D || geometry.Bottom > prepared.SourceHeight + 0.01D)) {
                if (!TryClampToPage(ref geometry, prepared.SourceWidth, prepared.SourceHeight)) {
                    outsideSource++;
                    continue;
                }
            }
            x = geometry.Left; y = geometry.Top; width = geometry.Width; height = geometry.Height;
            double confidence = span.Confidence ?? result.Confidence ?? options.ConfidenceWhenUnavailable;
            if (!IsFinite(confidence) || confidence < 0D || confidence > 1D) {
                invalidConfidence++;
                continue;
            }
            if (!span.Confidence.HasValue && !result.Confidence.HasValue) usedFallbackConfidence = true;
            words.Add(new ProjectedOcrWord(
                spanText.Trim(),
                x,
                y,
                width,
                height,
                confidence,
                index,
                NormalizeHierarchyId(
                    span.BlockId,
                    ref inspectedHierarchyCharacters,
                    options.MaxOcrHierarchyCharactersPerPage,
                    ref discardedHierarchyId),
                NormalizeHierarchyId(
                    span.ParagraphId,
                    ref inspectedHierarchyCharacters,
                    options.MaxOcrHierarchyCharactersPerPage,
                    ref discardedHierarchyId),
                NormalizeHierarchyId(
                    span.LineId,
                    ref inspectedHierarchyCharacters,
                    options.MaxOcrHierarchyCharactersPerPage,
                    ref discardedHierarchyId), geometry, recognitionBounds));
        }

        if (unplaced > 0) diagnostics.Add("ocr-span-geometry: " + Count(unplaced) + " recognized spans were left out because they have no valid place on the page.");
        if (outsideSource > 0) diagnostics.Add("ocr-span-outside-source: " + Count(outsideSource) + " recognized spans were left out because they lie outside the original page once the image cleanup is undone.");
        if (invalidConfidence > 0) diagnostics.Add("ocr-confidence-invalid: " + Count(invalidConfidence) + " recognized spans were left out because their confidence is not a value from 0 through 1.");
        if (words.Count == 0 && !string.IsNullOrWhiteSpace(returnedText)) {
            diagnostics.Add("ocr-span-geometry-missing: The OCR engine returned text without usable word or line geometry, so it could not be placed on the PDF page.");
        }
        if (usedFallbackConfidence) {
            diagnostics.Add("ocr-confidence-unavailable: The OCR engine did not report confidence; the configured fallback confidence was used.");
        }
        if (discardedHierarchyId) {
            diagnostics.Add("ocr-hierarchy-id-limit: One or more OCR hierarchy identifiers exceeded 256 characters and were discarded.");
        }

        EnsureCharacters(words.Select(static word => word.Text), options.MaxOcrTextCharactersPerPage, nameof(options.MaxOcrTextCharactersPerPage));
        if (diagnostics.Count > options.MaxDiagnosticsPerPage)
            throw PdfReadLimit.Exceeded(nameof(options.MaxDiagnosticsPerPage), options.MaxDiagnosticsPerPage, diagnostics.Count);
        EnsureCharacters(diagnostics, options.MaxDiagnosticCharactersPerPage, nameof(options.MaxDiagnosticCharactersPerPage));
        string providerValue = NormalizeProviderMetadata(result.Provider, options.MaxProviderMetadataCharactersPerPage)
            ?? engineId;
        string? modelValue = NormalizeProviderMetadata(result.Model, options.MaxProviderMetadataCharactersPerPage);
        string? languageValue = NormalizeProviderMetadata(result.Language, options.MaxProviderMetadataCharactersPerPage)
            ?? NormalizeProviderMetadata(options.Language, options.MaxProviderMetadataCharactersPerPage);
        EnsureCharacters(
            new[] { providerValue, modelValue ?? string.Empty, languageValue ?? string.Empty },
            options.MaxProviderMetadataCharactersPerPage, nameof(options.MaxProviderMetadataCharactersPerPage));
        return new ProjectedOcrResult(
            words.AsReadOnly(),
            diagnostics.AsReadOnly(),
            providerValue,
            modelValue,
            languageValue, Array.AsReadOnly(returnedDiagnostics.Where(item => item != null).Select(item => new PdfOcrProviderDiagnostic(item)).ToArray()));
    }

    private static string Count(int value) => value.ToString(System.Globalization.CultureInfo.InvariantCulture);

    private static PdfOcrPageMergeResult MergePage(
        PdfLogicalPage nativePage,
        IReadOnlyList<PdfSelectionQuad> nativeTextBounds,
        ProjectedOcrResult result,
        PdfOcrMergeOptions options,
        CancellationToken cancellationToken,
        PreparedPage? prepared = null) {
        if (nativePage.TextBlocks.Count > options.MaxNativeTextBlocksPerPage) {
            throw PdfReadLimit.Exceeded(nameof(options.MaxNativeTextBlocksPerPage), options.MaxNativeTextBlocksPerPage, nativePage.TextBlocks.Count);
        }
        var accepted = new List<PdfRecognizedWord>(result.Words.Count);
        var evidence = new List<PdfOcrWordEvidence>(result.Words.Count);
        int lowConfidence = 0;
        int nativeOverlap = 0;
        long overlapComparisons = 0;
        int uncheckedWords = 0;
        string? exceededLimit = null;
        var nativeText = new PdfOcrNativeTextIndex(nativeTextBounds);
        int[]? turns = PdfOcrTextTurns.Find(result.Words, static word => word.Text,
            static word => word.RecognitionBounds ?? new PdfLogicalVisualBounds(word.X, word.Y, word.X + word.Width, word.Y + word.Height),
            static word => word.Sequence, static word => (word.BlockId, word.ParagraphId, word.LineId), cancellationToken);
        for (int index = 0; index < result.Words.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            ProjectedOcrWord word = result.Words[index];
            int turn = turns?[index] ?? 0;
            var normalized = new PdfRecognizedWord(
                word.Text,
                word.X,
                word.Y,
                word.Width,
                word.Height,
                word.Confidence,
                word.Sequence,
                word.BlockId,
                word.ParagraphId,
                word.LineId, turn == 0 ? word.Geometry : PdfOcrTextTurns.Turn(word.Geometry ?? new PdfSelectionQuad(
                    new PdfSelectionPoint(word.X, word.Y), new PdfSelectionPoint(word.X + word.Width, word.Y),
                    new PdfSelectionPoint(word.X + word.Width, word.Y + word.Height), new PdfSelectionPoint(word.X, word.Y + word.Height)), turn),
                word.RecognitionBounds) { Turn = turn };
            if (word.Confidence < options.MinConfidence) {
                lowConfidence++;
                evidence.Add(new PdfOcrWordEvidence(normalized, PdfOcrWordDisposition.LowConfidence));
                continue;
            }
            bool overlaps = false;
            if (exceededLimit == nameof(options.MaxNativeTextOverlapComparisonsPerPage)) uncheckedWords++;
            else try {
                overlaps = OverlapsNativeText(
                    normalized,
                    nativeText,
                    options.NativeTextOverlapThreshold,
                    options.MaxNativeTextOverlapComparisonsPerPage,
                    options.MaxNativeTextOverlapIntersectionsPerWord,
                    ref overlapComparisons,
                    cancellationToken);
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf) {
                // The page is recognized already. A word that may repeat the native text is better than losing it.
                uncheckedWords++;
                exceededLimit = exception.LimitName;
            }
            if (overlaps) {
                nativeOverlap++;
                evidence.Add(new PdfOcrWordEvidence(normalized, PdfOcrWordDisposition.NativeTextOverlap));
                continue;
            }
            accepted.Add(normalized);
            evidence.Add(new PdfOcrWordEvidence(normalized, PdfOcrWordDisposition.Accepted));
        }

        accepted.Sort(static (left, right) => {
            int y = left.Y.CompareTo(right.Y);
            return y != 0 ? y : left.X.CompareTo(right.X);
        });
        return new PdfOcrPageMergeResult(
            nativePage.PageNumber,
            accepted.AsReadOnly(),
            lowConfidence,
            nativeOverlap,
            AddMergeDiagnostics(result.Diagnostics, lowConfidence, options.MinConfidence, uncheckedWords, exceededLimit),
            string.Empty,
            result.Provider,
            result.Model,
            result.Language,
            evidence.AsReadOnly(), prepared?.Report, prepared?.RecognitionWidth, prepared?.RecognitionHeight, result.ProviderDiagnostics);
    }

    private static IReadOnlyList<string> AddMergeDiagnostics(IReadOnlyList<string> diagnostics, int lowConfidence, double minimumConfidence,
        int uncheckedWords, string? exceededLimit) {
        if (lowConfidence == 0 && uncheckedWords == 0) return diagnostics;
        var result = new List<string>(diagnostics);
        if (lowConfidence > 0) {
            result.Add(string.Format(System.Globalization.CultureInfo.InvariantCulture,
                "ocr-low-confidence: {0} of the recognized words were left out because their confidence is below MinConfidence ({1:0.###}).",
                lowConfidence, minimumConfidence));
        }
        if (uncheckedWords > 0) {
            result.Add(string.Format(System.Globalization.CultureInfo.InvariantCulture,
                "ocr-overlap-limit: {0} recognized words were kept without a complete check for native text in the same place because {1} was reached.",
                uncheckedWords, exceededLimit));
        }
        return result.AsReadOnly();
    }

    // Shared by scanned-format PDF adapters after engine-neutral OCR execution.
    internal static bool TryConvertRegion(
        OcrRegion region,
        OcrCoordinateUnit unit,
        OcrRequest request,
        out double x,
        out double y,
        out double width,
        out double height) {
        x = region.X;
        y = region.Y;
        width = region.Width;
        height = region.Height;
        if (request.Region == null || request.RegionCoordinateUnit != OcrCoordinateUnit.Points ||
            !request.PixelWidth.HasValue || !request.PixelHeight.HasValue ||
            request.Region.Width <= 0D || request.Region.Height <= 0D ||
            request.PixelWidth.Value <= 0 || request.PixelHeight.Value <= 0) return false;
        double pageWidth = request.Region.Width;
        double pageHeight = request.Region.Height;
        switch (unit) {
            case OcrCoordinateUnit.Pixels:
                double scaleX = request.PixelWidth.Value / pageWidth;
                double scaleY = request.PixelHeight.Value / pageHeight;
                x /= scaleX;
                y /= scaleY;
                width /= scaleX;
                height /= scaleY;
                break;
            case OcrCoordinateUnit.Points:
                break;
            case OcrCoordinateUnit.Normalized:
                x *= pageWidth;
                y *= pageHeight;
                width *= pageWidth;
                height *= pageHeight;
                break;
            default:
                return false;
        }
        if (!IsFinite(x) || !IsFinite(y) || !IsFinite(width) || !IsFinite(height) || width <= 0D || height <= 0D) return false;
        if (x >= 0D && y >= 0D && x + width <= pageWidth + 0.01D && y + height <= pageHeight + 0.01D) return true;
        // Engines round or pad the box of a word at the edge of the page. A word whose middle is on the page belongs to it.
        if (!IsOnPage(x + width / 2D, y + height / 2D, pageWidth, pageHeight)) return false;
        double right = Math.Min(pageWidth, x + width), bottom = Math.Min(pageHeight, y + height);
        x = Math.Max(0D, x);
        y = Math.Max(0D, y);
        width = right - x;
        height = bottom - y;
        return width > 0D && height > 0D;
    }

    private static bool IsOnPage(double x, double y, double width, double height) => x >= 0D && y >= 0D && x <= width && y <= height;

    private static bool TryClampToPage(ref PdfSelectionQuad geometry, double width, double height) {
        PdfSelectionPoint Clamp(PdfSelectionPoint point) => new(Math.Min(width, Math.Max(0D, point.X)), Math.Min(height, Math.Max(0D, point.Y)));
        if (!IsOnPage((geometry.Left + geometry.Right) / 2D, (geometry.Top + geometry.Bottom) / 2D, width, height)) return false;
        geometry = new PdfSelectionQuad(Clamp(geometry.TopLeft), Clamp(geometry.TopRight), Clamp(geometry.BottomRight), Clamp(geometry.BottomLeft));
        return geometry.Width > 0D && geometry.Height > 0D;
    }

    private static bool OverlapsNativeText(
        PdfRecognizedWord word,
        PdfOcrNativeTextIndex nativeText,
        double threshold,
        long maximumComparisons,
        int maximumRetainedIntersections,
        ref long comparisons,
        CancellationToken cancellationToken) {
        long spent = comparisons;
        try {
            return PdfSelectionCoverage.Covers(word.Geometry, nativeText.FindNear(word.Geometry, Consume), threshold, Consume,
                cancellationToken, maximumRetainedIntersections, nameof(PdfOcrMergeOptions.MaxNativeTextOverlapIntersectionsPerWord));
        } finally { comparisons = spent; }

        void Consume(long work) {
            if (work > maximumComparisons - spent)
                throw PdfReadLimit.Exceeded(nameof(PdfOcrMergeOptions.MaxNativeTextOverlapComparisonsPerPage), maximumComparisons, maximumComparisons + 1);
            spent += work;
        }
    }
    private static string? NormalizeHierarchyId(
        string? value,
        ref long inspectedCharacters,
        int maximumCharacters,
        ref bool discarded) {
        if (string.IsNullOrEmpty(value)) return null;
        string raw = value!;
        inspectedCharacters = AddCharacters(inspectedCharacters, raw.Length, maximumCharacters, nameof(PdfOcrMergeOptions.MaxOcrHierarchyCharactersPerPage));
        if (raw.Length > 256) {
            discarded = true;
            return null;
        }
        string normalized = raw.Trim();
        return normalized.Length == 0 ? null : normalized;
    }

    private static string? NormalizeProviderMetadata(string? value, int maximumCharacters) {
        if (string.IsNullOrEmpty(value)) return null;
        string raw = value!;
        if (raw.Length > maximumCharacters) {
            throw PdfReadLimit.Exceeded(nameof(PdfOcrMergeOptions.MaxProviderMetadataCharactersPerPage), maximumCharacters, raw.Length);
        }
        string normalized = raw.Trim();
        return normalized.Length == 0 ? null : normalized;
    }

    private static void EnsurePngSupport(OcrEngineCapabilities? capabilities) {
        if (capabilities == null || capabilities.SupportsMediaType("image/png")) return;
        throw new NotSupportedException("The OCR engine does not advertise support for rendered PNG pages.");
    }

    private static void EnsureCharacters(IEnumerable<string> values, int maximum, string limitName) {
        long total = 0;
        foreach (string value in values) {
            total = AddCharacters(total, value?.Length ?? 0, maximum, limitName);
        }
    }

    private static long AddCharacters(long total, int count, int maximum, string limitName) {
        long updated = checked(total + count);
        if (updated > maximum) throw PdfReadLimit.Exceeded(limitName, maximum, updated);
        return updated;
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    private sealed class ProjectedOcrResult {
        internal ProjectedOcrResult(
            IReadOnlyList<ProjectedOcrWord> words,
            IReadOnlyList<string> diagnostics,
            string provider,
            string? model,
            string? language, IReadOnlyList<PdfOcrProviderDiagnostic> providerDiagnostics) {
            Words = words;
            Diagnostics = diagnostics;
            Provider = provider;
            Model = model;
            Language = language;
            ProviderDiagnostics = providerDiagnostics;
        }
        internal IReadOnlyList<ProjectedOcrWord> Words { get; }
        internal IReadOnlyList<string> Diagnostics { get; }
        internal string Provider { get; }
        internal string? Model { get; }
        internal string? Language { get; }
        internal IReadOnlyList<PdfOcrProviderDiagnostic> ProviderDiagnostics { get; }
    }

    private sealed class ProjectedOcrWord {
        internal ProjectedOcrWord(string text, double x, double y, double width, double height, double confidence, int sequence, string? blockId, string? paragraphId, string? lineId, PdfSelectionQuad geometry, PdfLogicalVisualBounds? recognitionBounds) {
            Text = text;
            X = x;
            Y = y;
            Width = width;
            Height = height;
            Confidence = confidence;
            Sequence = sequence;
            BlockId = blockId;
            ParagraphId = paragraphId;
            LineId = lineId;
            Geometry = geometry;
            RecognitionBounds = recognitionBounds;
        }
        internal string Text { get; }
        internal double X { get; }
        internal double Y { get; }
        internal double Width { get; }
        internal double Height { get; }
        internal double Confidence { get; }
        internal int Sequence { get; }
        internal string? BlockId { get; }
        internal string? ParagraphId { get; }
        internal string? LineId { get; }
        internal PdfSelectionQuad Geometry { get; }
        internal PdfLogicalVisualBounds? RecognitionBounds { get; }
    }

}
