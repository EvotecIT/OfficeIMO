using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfOcrExecutionTests {
    [Theory]
    [InlineData(true, 2)]
    [InlineData(false, 1)]
    public async Task Ocr_BoundsOutstandingPagesAndRetainsSelectionOrder(bool concurrent, int expectedOutstanding) {
        var engine = new ControlledEngine(concurrent);
        var document = PdfDocument.Create().Paragraph(p => p.AddText("One")).PageBreak()
            .Paragraph(p => p.AddText("Two")).PageBreak().Paragraph(p => p.AddText("Three"));
        Task<PdfOcrMergeResult> operation = document.ReadWithOcrAsync(engine, new PdfOcrMergeOptions {
            Dpi = 36,
            MaxConcurrentPages = 2,
            ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(3, 1, 2) }
        });
        await engine.WaitForCallsAsync(expectedOutstanding);
        Assert.Equal(expectedOutstanding, engine.CallCount);
        if (concurrent) {
            engine.Complete(1);
            await engine.WaitForCallsAsync(3);
            Assert.Equal(2, engine.ActiveCalls);
            engine.Complete(2);
            engine.Complete(3);
        } else {
            engine.Complete(3);
            await engine.WaitForCallsAsync(2);
            engine.Complete(1);
            await engine.WaitForCallsAsync(3);
            engine.Complete(2);
        }
        PdfOcrMergeResult result = await operation;
        Assert.Equal(new[] { 3, 1, 2 }, result.Pages.Select(page => page.PageNumber));
        Assert.Equal(0, engine.ActiveCalls);
    }

    [Fact]
    public async Task Ocr_KeepsTheOtherPagesWhenOnePageFails() {
        var engine = new DelegateOcrEngine("one-bad-page", (request, _) => request.PageNumber == 2
                ? Task.FromException<OcrResult>(new InvalidOperationException("Unreadable"))
                : Task.FromResult(new OcrResult()),
            new OcrEngineCapabilities { SupportsConcurrentRequests = true, SupportedMediaTypes = new[] { "image/png" } });

        var failure = await Assert.ThrowsAsync<PdfOcrIncompleteException>(() => Pages(5).ReadWithOcrAsync(engine,
            new PdfOcrMergeOptions { Dpi = 36, MaxConcurrentPages = 2 }));

        Assert.Equal(new[] { 1, 3, 4, 5 }, failure.Result.Pages.Select(page => page.PageNumber));
        Assert.Equal(2, Assert.Single(failure.FailedPages).Key);
        Assert.IsType<OcrEngineExecutionException>(failure.InnerException);
    }

    [Fact]
    public async Task Ocr_StopsCallingAnEngineThatKeepsFailing() {
        int calls = 0;
        var engine = new DelegateOcrEngine("gone", (request, _) => Interlocked.Increment(ref calls) == 1
            ? Task.FromResult(new OcrResult())
            : Task.FromException<OcrResult>(new InvalidOperationException("Unavailable")),
            new OcrEngineCapabilities { SupportedMediaTypes = new[] { "image/png" } });

        var failure = await Assert.ThrowsAsync<PdfOcrIncompleteException>(() => Pages(8).ReadWithOcrAsync(engine,
            new PdfOcrMergeOptions { Dpi = 36 }));

        Assert.Equal(4, calls);
        Assert.Equal(1, Assert.Single(failure.Result.Pages).PageNumber);
        Assert.Equal(7, failure.FailedPages.Count);
    }

    [Fact]
    public async Task Ocr_StopsCallingAnEngineThatKeepsFailingToDetectTheOrientation() {
        int calls = 0;
        var engine = new DelegateOcrEngine("no-orientation", (request, _) => {
            Interlocked.Increment(ref calls);
            return request.PageNumber == 1
                ? Task.FromResult(new OcrResult())
                : Task.FromException<OcrResult>(new InvalidOperationException("Unavailable"));
        }, new OcrEngineCapabilities { SupportsOrientationDetection = true, SupportedMediaTypes = new[] { "image/png" } });

        var failure = await Assert.ThrowsAsync<PdfOcrIncompleteException>(() => Pages(8).ReadWithOcrAsync(engine,
            new PdfOcrMergeOptions { Dpi = 36, DetectOrientation = true }));

        // Two calls for the first page, then one for each of the three that fail.
        Assert.Equal(5, calls);
        Assert.Equal(7, failure.FailedPages.Count);
    }

    [Fact]
    public async Task Ocr_KeepsCallingAWorkingEngineAfterPagesThatAreTooLarge() {
        var engine = new DelegateOcrEngine("working", (_, _) => Task.FromResult(new OcrResult()),
            new OcrEngineCapabilities { SupportedMediaTypes = new[] { "image/png" } });
        var document = PdfDocument.Create();
        for (int page = 1; page <= 6; page++) {
            if (page > 1) document.PageBreak();
            document.Paragraph(p => p.AddText("Page"));
            if (page is > 1 and < 6) document.Paragraph(p => p.AddText("Second block"));
        }

        var failure = await Assert.ThrowsAsync<PdfOcrIncompleteException>(() => document.ReadWithOcrAsync(engine,
            new PdfOcrMergeOptions { Dpi = 36, MaxNativeTextBlocksPerPage = 1 }));

        Assert.Equal(new[] { 1, 6 }, failure.Result.Pages.Select(page => page.PageNumber));
        Assert.Equal(new[] { 2, 3, 4, 5 }, failure.FailedPages.Keys.OrderBy(page => page));
    }

    private static PdfDocument Pages(int count) {
        var document = PdfDocument.Create();
        for (int page = 1; page <= count; page++) {
            if (page > 1) document.PageBreak();
            document.Paragraph(p => p.AddText("Page"));
        }
        return document;
    }

    [Fact]
    public async Task Ocr_CancellationReachesOutstandingProviders() {
        var engine = new ControlledEngine(true);
        var document = PdfDocument.Create().Paragraph(p => p.AddText("One")).PageBreak().Paragraph(p => p.AddText("Two"));
        using var cancellation = new CancellationTokenSource();
        Task<PdfOcrMergeResult> operation = document.ReadWithOcrAsync(engine,
            new PdfOcrMergeOptions { Dpi = 36, MaxConcurrentPages = 2 }, cancellationToken: cancellation.Token);
        await engine.WaitForCallsAsync(2);
        cancellation.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => operation);
        await engine.WaitForIdleAsync();
        Assert.Equal(0, engine.ActiveCalls);
    }

    [Fact]
    public async Task Ocr_PreservesSynchronousProviderFailureWhenCancellingRemainingWork() {
        var engine = new DelegateOcrEngine("failure", (request, token) =>
            Task.FromException<OcrResult>(new InvalidOperationException("Provider unavailable")),
            new OcrEngineCapabilities { SupportsConcurrentRequests = true, SupportedMediaTypes = new[] { "image/png" } });
        var document = PdfDocument.Create().Paragraph(p => p.AddText("One")).PageBreak().Paragraph(p => p.AddText("Two"));
        var failure = await Assert.ThrowsAsync<OcrEngineExecutionException>(() => document.ReadWithOcrAsync(engine,
            new PdfOcrMergeOptions { Dpi = 36, MaxConcurrentPages = 2 }));
        Assert.Equal(OcrEngineFailureKind.ProviderFailure, failure.Kind);
        Assert.DoesNotContain("Provider unavailable", failure.Message);
        Assert.Null(failure.InnerException);
    }

    [Fact]
    public async Task Ocr_PreservesRenderWarningsWithProviderDiagnostics() {
        var document = PdfDocument.Create().Paragraph(p => p.AddText("Font fallback"));
        string[] renderWarnings = document.Render.Pages().Single().Diagnostics.ToArray();
        Assert.NotEmpty(renderWarnings);
        var engine = new ControlledEngine(false, completeImmediately: true);
        PdfOcrMergeResult result = await document.ReadWithOcrAsync(engine);
        PdfOcrPageMergeResult page = Assert.Single(result.Pages);
        foreach (string warning in renderWarnings) Assert.Contains(warning, page.Diagnostics);
        Assert.Contains("provider: fixture", page.Diagnostics);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Ocr_ClassifiesRenderDiagnosticLimitsAsOcrArtifacts(bool preview) {
        var document = PdfDocument.Create().Paragraph(p => p.AddText("Font fallback"));
        var options = new PdfOcrMergeOptions { MaxDiagnosticCharactersPerPage = 1 };

        OfficeLimitExceededException exception = preview
            ? await Assert.ThrowsAsync<OfficeLimitExceededException>(() => document.PreviewScanAsync(1, options))
            : await Assert.ThrowsAsync<OfficeLimitExceededException>(() => document.ReadWithOcrAsync(
                new ControlledEngine(false, completeImmediately: true), options));

        Assert.Equal(nameof(PdfOcrMergeOptions.MaxDiagnosticCharactersPerPage), exception.LimitName);
        Assert.Equal(1, exception.Limit);
    }

    [Fact]
    public void Ocr_NativeSpanBudgetsStopParsingAtTheProducingSpan() {
        string content = "BT /F1 12 Tf (A) Tj (B) Tj ET " + string.Concat(Enumerable.Repeat("q Q ", 100));
        int observedSpans = 0;

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => TextContentParser.Parse(
            content,
            static (_, bytes) => System.Text.Encoding.ASCII.GetString(bytes),
            static (_, bytes) => bytes.Length * 500D,
            maxOperations: 10,
            onTextSpan: characters => {
                Assert.Equal(1, characters);
                if (++observedSpans > 1)
                    throw PdfReadLimit.Exceeded(nameof(PdfOcrMergeOptions.MaxNativeTextBlocksPerPage), 1, observedSpans);
            }));

        Assert.Equal(nameof(PdfOcrMergeOptions.MaxNativeTextBlocksPerPage), exception.LimitName);
        Assert.Equal(2, observedSpans);
    }

    [Fact]
    public void Ocr_NativeSpanLimitsApplyToTheInteractionExtraction() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(p => p.AddText("First"))
            .Paragraph(p => p.AddText("Second"))
            .ToBytes();
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        OfficeLimitExceededException blocks = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfPageInteractionMap.GetOcrOverlapTextSpanBounds(page, 1, nameof(PdfOcrMergeOptions.MaxNativeTextBlocksPerPage),
                100, nameof(PdfOcrMergeOptions.MaxNativeTextCharactersPerPage), CancellationToken.None));
        OfficeLimitExceededException characters = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfPageInteractionMap.GetOcrOverlapTextSpanBounds(page, 100, nameof(PdfOcrMergeOptions.MaxNativeTextBlocksPerPage),
                1, nameof(PdfOcrMergeOptions.MaxNativeTextCharactersPerPage), CancellationToken.None));

        Assert.Equal(nameof(PdfOcrMergeOptions.MaxNativeTextBlocksPerPage), blocks.LimitName);
        Assert.Equal(1, blocks.Limit);
        Assert.Equal(nameof(PdfOcrMergeOptions.MaxNativeTextCharactersPerPage), characters.LimitName);
        Assert.Equal(1, characters.Limit);
    }

    [Fact]
    public void Ocr_NativeTextBudgetStopsDecodingBeforeTheBroaderReadLimit() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(p => p.AddText(new string('A', 1000)))
            .ToBytes();
        PdfReadPage page = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxDecodedTextCharacters = 100 }
        }).Pages[0];

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfPageInteractionMap.GetOcrOverlapTextSpanBounds(page, 100, nameof(PdfOcrMergeOptions.MaxNativeTextBlocksPerPage),
                10, nameof(PdfOcrMergeOptions.MaxNativeTextCharactersPerPage), CancellationToken.None));

        Assert.Equal(nameof(PdfOcrMergeOptions.MaxNativeTextCharactersPerPage), error.LimitName);
        Assert.Equal(10, error.Limit);
    }

    [Fact]
    public void Ocr_NativeSpanExtractionHonorsCancellationBeforeParsing() {
        byte[] pdf = PdfDocument.Create().Paragraph(p => p.AddText("Native text")).ToBytes();
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() =>
            page.GetInteractionTextSpans(100, 100, cancellation.Token));
    }

    [Fact]
    public async Task Ocr_RejectsOversizedPngBeforeCallingProvider() {
        var engine = new ControlledEngine(false, completeImmediately: true);
        var document = PdfDocument.Create().Paragraph(p => p.AddText("Page"));
        await Assert.ThrowsAsync<OfficeLimitExceededException>(() => document.ReadWithOcrAsync(engine,
            new PdfOcrMergeOptions { MaxRenderedBytesPerPage = 8 }));
        Assert.Equal(0, engine.CallCount);
    }

    private sealed class ControlledEngine : IOcrEngine {
        private readonly object _gate = new object();
        private readonly Dictionary<int, TaskCompletionSource<OcrResult>> _requests = new();
        private readonly bool _completeImmediately;
        private int _calls;
        private int _active;
        private readonly TaskCompletionSource<bool> _idle = new(TaskCreationOptions.RunContinuationsAsynchronously);
        internal ControlledEngine(bool concurrent, bool completeImmediately = false) {
            _completeImmediately = completeImmediately;
            Capabilities = new OcrEngineCapabilities {
                SupportsConcurrentRequests = concurrent, SupportedMediaTypes = new[] { "image/png" }
            };
        }
        public string Id => "controlled";
        public OcrEngineCapabilities Capabilities { get; }
        internal int CallCount => Volatile.Read(ref _calls);
        internal int ActiveCalls => Volatile.Read(ref _active);
        public async Task<OcrResult> RecognizeAsync(OcrRequest request, CancellationToken cancellationToken = default) {
            var completion = new TaskCompletionSource<OcrResult>(TaskCreationOptions.RunContinuationsAsynchronously);
            lock (_gate) _requests.Add(request.PageNumber!.Value, completion);
            Interlocked.Increment(ref _active);
            Interlocked.Increment(ref _calls);
            using var registration = cancellationToken.Register(() => completion.TrySetCanceled());
            try {
                if (_completeImmediately) Complete(request.PageNumber.Value);
                return await completion.Task.ConfigureAwait(false);
            } finally {
                if (Interlocked.Decrement(ref _active) == 0) _idle.TrySetResult(true);
            }
        }
        internal void Complete(int page) {
            lock (_gate) _requests[page].TrySetResult(new OcrResult {
                Diagnostics = new[] { new OcrDiagnostic { Code = "provider", Message = "fixture" } }
            });
        }
        internal async Task WaitForCallsAsync(int count) {
            using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
            while (CallCount < count) await Task.Delay(10, timeout.Token);
        }
        internal async Task WaitForIdleAsync() {
            // The shared runner returns promptly on cancellation even when a provider ignores it.
            // A cooperative provider settles asynchronously; require that settlement without a race.
            Assert.Same(_idle.Task, await Task.WhenAny(_idle.Task, Task.Delay(TimeSpan.FromSeconds(30))));
            await _idle.Task;
        }
    }
}
