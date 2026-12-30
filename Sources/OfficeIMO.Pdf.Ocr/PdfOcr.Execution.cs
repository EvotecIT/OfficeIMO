using System.Collections.Concurrent;
using System.Runtime.ExceptionServices;
using OfficeIMO.Ocr;

namespace OfficeIMO.Pdf.Ocr;

internal static partial class PdfOcr {
    // A broken or hanging provider must not be called for every page of a long scan.
    private const int MaxConsecutiveFailures = 3;

    // Parsing and rendering remain on one producer: parsed-page caches are not concurrent collections.
    // Only provider requests and projection of their independent results overlap.
    private static async Task<RecognizedPages> RecognizePagesAsync(
        PdfReadDocument document,
        PdfReadDocument overlapDocument,
        PdfDocumentReadResult logical,
        IReadOnlyList<int> selectedPages,
        OcrEngineExecution engine,
        PdfOcrMergeOptions options,
        CancellationToken cancellationToken) {
        int concurrency = engine.Capabilities.SupportsConcurrentRequests ? options.MaxConcurrentPages : 1;
        var renderOptions = new PdfImageExportOptions {
            Format = global::OfficeIMO.OfficeImageExportFormat.Png,
            Scale = options.Dpi / 96D,
            ImageCodec = options.ImageCodec,
            MaxRasterPixels = options.MaxPixelsPerPage, RasterOverflowBehavior = global::OfficeIMO.OfficeRasterOverflowBehavior.Throw,
            MaxOutputBytesPerPage = options.MaxRenderedBytesPerPage,
            MaxDiagnosticsPerPage = options.MaxDiagnosticsPerPage,
            MaxDiagnosticCharactersPerPage = options.MaxDiagnosticCharactersPerPage
        };
        renderOptions.Validate();
        var results = new PdfOcrPageMergeResult[selectedPages.Count];
        var pending = new List<Task>();
        var failures = new ConcurrentDictionary<int, Exception>();
        ExceptionDispatchInfo? firstFailure = null;
        int consecutiveFailures = 0;
        var nativePages = logical.Pages.GroupBy(static page => page.PageNumber)
            .ToDictionary(static group => group.Key, static group => group.First());
        using var workCancellation = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        try {
            for (int index = 0; index < selectedPages.Count; index++) {
                if (pending.Count >= concurrency) {
                    Task completed = await Task.WhenAny(pending).ConfigureAwait(false);
                    await completed.ConfigureAwait(false);
                    pending.Remove(completed);
                }
                workCancellation.Token.ThrowIfCancellationRequested();
                int pageNumber = selectedPages[index];
                if (Volatile.Read(ref consecutiveFailures) >= MaxConsecutiveFailures) {
                    failures.TryAdd(pageNumber, new OperationCanceledException(
                        $"The page was not started because recognition failed for {MaxConsecutiveFailures} pages in a row."));
                    continue;
                }
                try {
                    PdfPageRenderResult render = RenderOcrPage(
                        document, pageNumber, renderOptions, workCancellation.Token);
                    if (render.Diagnostics.Count > options.MaxDiagnosticsPerPage)
                        throw PdfReadLimit.Exceeded(nameof(options.MaxDiagnosticsPerPage), options.MaxDiagnosticsPerPage, render.Diagnostics.Count);
                    EnsureCharacters(render.Diagnostics, options.MaxDiagnosticCharactersPerPage, nameof(options.MaxDiagnosticCharactersPerPage));
                    IReadOnlyList<PdfSelectionQuad> nativeBounds = PdfPageInteractionMap.GetOcrOverlapTextSpanBounds(
                        overlapDocument.Pages[pageNumber - 1], options.MaxNativeTextBlocksPerPage, nameof(options.MaxNativeTextBlocksPerPage),
                        options.MaxNativeTextCharactersPerPage, nameof(options.MaxNativeTextCharactersPerPage), workCancellation.Token);
                    (double width, double height) = document.Pages[pageNumber - 1].GetInteractionPageSize();
                    string candidateId = "pdf-page-" + pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    var request = new OcrRequest {
                        Payload = render.Bytes!,
                        MediaType = "image/png",
                        FileName = candidateId + ".png",
                        SourceId = options.SourceId,
                        SourceName = options.SourceName,
                        CandidateId = candidateId,
                        CandidateKind = "page",
                        PageNumber = pageNumber,
                        PixelWidth = render.Width,
                        PixelHeight = render.Height,
                        Region = new OcrRegion { X = 0D, Y = 0D, Width = width, Height = height },
                        RegionCoordinateUnit = OcrCoordinateUnit.Points,
                        Language = options.Language,
                        ProviderOptions = options.ProviderOptions
                    };
                    pending.Add(RecognizePageAsync(index, request, render.Diagnostics, nativePages[pageNumber], nativeBounds));
                } catch (Exception exception) when (IsPageFailure(exception)) {
                    RecordFailure(pageNumber, exception);
                }
            }
            await Task.WhenAll(pending).ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            PdfOcrPageMergeResult[] finished = results.Where(static page => page != null).ToArray();
            if (finished.Length == 0) firstFailure?.Throw();
            return new RecognizedPages(Array.AsReadOnly(finished), failures, firstFailure?.SourceException);
        } catch {
            workCancellation.Cancel();
            // Observe every started operation before disposing its cancellation scope.
            try { await Task.WhenAll(pending).ConfigureAwait(false); } catch { }
            throw;
        }

        // Only the caller's cancellation ends the document. Everything else is about one page.
        bool IsPageFailure(Exception exception) => exception is not OutOfMemoryException && !cancellationToken.IsCancellationRequested;

        void RecordFailure(int pageNumber, Exception exception) {
            Interlocked.CompareExchange(ref firstFailure, ExceptionDispatchInfo.Capture(exception), null);
            failures.TryAdd(pageNumber, exception);
        }

        // Only the provider's own failures count, also while it detects the orientation of a page. A page that is too large
        // says nothing about the provider.
        void CountProviderFailure(Exception exception) {
            if (IsPageFailure(exception)) Interlocked.Increment(ref consecutiveFailures);
        }

        async Task RecognizePageAsync(int index, OcrRequest request, IReadOnlyList<string> renderDiagnostics,
            PdfLogicalPage nativePage, IReadOnlyList<PdfSelectionQuad> nativeBounds) {
            try {
                PreparedPage prepared = await PreparePageAsync(request, engine, options, workCancellation.Token, CountProviderFailure).ConfigureAwait(false);
                if (prepared.HasGeometryTransform) {
                    prepared.RecognitionWidth = request.Region!.Width; prepared.RecognitionHeight = request.Region.Height;
                }
                OcrResult recognized;
                try {
                    recognized = await RecognizeWithLifetimeAsync(engine, request, options, workCancellation.Token).ConfigureAwait(false);
                    Interlocked.Exchange(ref consecutiveFailures, 0);
                } catch (Exception exception) {
                    CountProviderFailure(exception);
                    throw;
                }
                ProjectedOcrResult projected = ProjectResult(recognized, request, engine.Id, options, workCancellation.Token, prepared);
                if (renderDiagnostics.Count > 0 || prepared.Diagnostics.Count > 0) {
                    var diagnostics = new List<string>(renderDiagnostics);
                    diagnostics.AddRange(prepared.Diagnostics);
                    diagnostics.AddRange(projected.Diagnostics);
                    if (diagnostics.Count > options.MaxDiagnosticsPerPage) {
                        throw PdfReadLimit.Exceeded(nameof(options.MaxDiagnosticsPerPage), options.MaxDiagnosticsPerPage, diagnostics.Count);
                    }
                    EnsureCharacters(diagnostics, options.MaxDiagnosticCharactersPerPage, nameof(options.MaxDiagnosticCharactersPerPage));
                    projected = new ProjectedOcrResult(projected.Words, diagnostics.AsReadOnly(),
                        projected.Provider, projected.Model, projected.Language,
                        Array.AsReadOnly(prepared.ProviderDiagnostics.Concat(projected.ProviderDiagnostics).ToArray()));
                }
                results[index] = MergePage(nativePage, nativeBounds, projected, options, workCancellation.Token, prepared);
            } catch (Exception exception) when (IsPageFailure(exception)) {
                RecordFailure(request.PageNumber!.Value, exception);
            }
        }
    }

    private sealed record RecognizedPages(IReadOnlyList<PdfOcrPageMergeResult> Pages, IDictionary<int, Exception> Failures, Exception? FirstFailure);

    private static Task<OcrResult> RecognizeWithLifetimeAsync(OcrEngineExecution engine, OcrRequest request,
        PdfOcrMergeOptions options, CancellationToken token) {
        var limits = new OcrResultCaptureLimits(options.MaxOcrSpansPerPage, options.MaxDiagnosticsPerPage, 0);
        return options.AwaitProviderSettlement
            ? engine.RecognizeAttachedAsync(request, options.ProviderTimeout, limits, token)
            : engine.RecognizeAsync(request, options.ProviderTimeout, limits, token);
    }

    private static PdfPageRenderResult RenderOcrPage(PdfReadDocument document, int pageNumber,
        PdfImageExportOptions options, CancellationToken cancellationToken) {
        try {
            return PdfImageExportEngine.RenderPage(document, pageNumber, options, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf && exception.LimitName == nameof(PdfImageExportOptions.MaxOutputBytesPerPage)) {
            // OCR callers set this limit under its own name. The diagnostic limits have the same name in both options.
            throw PdfReadLimit.RenderOutputExceeded(nameof(PdfOcrMergeOptions.MaxRenderedBytesPerPage), exception.Limit, exception.Actual);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.ImageExport && exception.LimitName == nameof(PdfImageExportOptions.MaxRasterPixels)) {
            throw new OfficeLimitExceededException(exception.Owner, nameof(PdfOcrMergeOptions.MaxPixelsPerPage), exception.Limit, exception.Actual,
                exception.Message, exception, exception.Code, exception.Detail);
        }
    }
}
