using System.Collections.ObjectModel;
using System.Runtime.InteropServices;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfUnderstandingPipeline {
    private const int MinimumPagesForLayoutOverlap = 4;
    private const int MaximumOverlappedLayoutRuns = 4096;
    private const int MaximumOverlappedLayoutCharacters = 128 * 1024;

    // Concurrent document reads can continue on their caller when one read already owns the worker.
    private static int s_layoutOverlapReserved;
    private static int s_layoutCallbackQueued;

    private bool CanOverlapPageLayout(int[] pageNumbers, bool sharePageOperations) =>
        pageNumbers.Length >= MinimumPagesForLayoutOverlap &&
        Environment.ProcessorCount > 1 && !IsBrowserRuntime && !sharePageOperations &&
        Volatile.Read(ref s_layoutCallbackQueued) == 0 &&
        !_restrictLogicalProjectionToReadingOrder &&
        ReferenceEquals(_glyphDecoding, PdfAdvancedUnderstandingStages.GlyphDecoding) &&
        ReferenceEquals(_semanticClassification, PdfAdvancedUnderstandingStages.SemanticClassification) &&
        ReferenceEquals(_imageRegionDetection, PdfAdvancedUnderstandingStages.ImageRegionDetection) &&
        pageNumbers.Distinct().Count() == pageNumbers.Length;

#if NET8_0_OR_GREATER
    private static bool IsBrowserRuntime => OperatingSystem.IsBrowser();
#else
    private static bool IsBrowserRuntime => RuntimeInformation.IsOSPlatform(OSPlatform.Create("BROWSER"));
#endif

    // Admission bounds the extra layout scratch space. Larger pages keep the ordinary read limits.
    private static bool CanPrepareLayout(IReadOnlyList<PdfTextSpan> runs) {
        if (runs.Count == 0 || runs.Count > MaximumOverlappedLayoutRuns) return false;
        int remaining = MaximumOverlappedLayoutCharacters;
        for (int index = 0; index < runs.Count; index++) {
            PdfTextSpan run = runs[index];
            // Invisible ActualText can look up the page mapping during grouping.
            if (run.HasActualText && run.TextRenderingMode == 3) return false;
            int length = run.Text.Length;
            if (length > remaining) return false;
            remaining -= length;
        }
        return true;
    }

    private ReadOnlyCollection<PdfUnderstandingPageResult> RunPagesWithLayoutAhead(
        PdfReadDocument document, int[] pageNumbers, ISet<int> skipPaintedBorders,
        CancellationToken cancellationToken) {
        var pages = new List<PdfUnderstandingPageResult>(pageNumbers.Length);
        PendingPageLayout? pendingLayout = null;
        foreach (int pageNumber in pageNumbers) {
            try {
                cancellationToken.ThrowIfCancellationRequested();
                PdfReadPage page = document.Pages[pageNumber - 1];
                if (!skipPaintedBorders.Contains(pageNumber)) {
                    FinishPendingLayout();
                    pages.Add(RunPage(page, pageNumber, skipPaintedBorders: false, sharePageOperations: false, cancellationToken));
                    continue;
                }
                PdfUnderstandingPageContext context;
                IReadOnlyList<PdfTextSpan> runs;
                using (page.ReuseDecodedContent()) {
                    context = CreateContext(page, pageNumber, cancellationToken);
                    context.SkipPaintedBorders = true;
                    _ = RunPageCore(context, PageReadPhase.Decode, cancellationToken);
                    runs = context.DecodedRuns;
                    page.PrepareOptionalContentUsage(cancellationToken);
                    if (context.ReadingFrame is not null || !CanPrepareLayout(runs)) {
                        FinishPendingLayout();
                        pages.Add(RunPageCore(context, PageReadPhase.Layout, cancellationToken)!);
                        continue;
                    }
                }
                // Release the decoded-content scope before leaving layout on a worker.
                FinishPendingLayout();
                if (PendingPageLayout.TryQueue(() => RunPageCore(context, PageReadPhase.Layout, cancellationToken)!) is { } queued) {
                    pendingLayout = queued;
                } else {
                    pages.Add(RunPageCore(context, PageReadPhase.Layout, cancellationToken)!);
                }
            } catch {
                // An earlier page may have failed before this page failed during decoding.
                FinishPendingLayout();
                throw;
            }
        }
        FinishPendingLayout();
        return pages.AsReadOnly();

        void FinishPendingLayout() {
            if (pendingLayout is null) return;
            PendingPageLayout layout = pendingLayout;
            pendingLayout = null;
            pages.Add(layout.Complete());
        }
    }

    private sealed class PendingPageLayout {
        private Func<PdfUnderstandingPageResult>? _layout;
        private TaskCompletionSource<PdfUnderstandingPageResult>? _completion =
            new(TaskCreationOptions.RunContinuationsAsynchronously);

        private PendingPageLayout(Func<PdfUnderstandingPageResult> layout) => _layout = layout;

        internal static PendingPageLayout? TryQueue(Func<PdfUnderstandingPageResult> layout) {
            if (Interlocked.CompareExchange(ref s_layoutCallbackQueued, 1, 0) != 0) return null;
            bool queued = false;
            try {
                var pending = new PendingPageLayout(layout);
                // The built-in layout uses invariant operations and needs no caller ambient state.
                queued = ThreadPool.UnsafeQueueUserWorkItem(static state => {
                    Volatile.Write(ref s_layoutCallbackQueued, 0);
                    ((PendingPageLayout)state!).TryRun();
                }, pending);
                return queued ? pending : null;
            } finally {
                // The callback releases the slot at dequeue, even if its caller already ran the layout.
                if (!queued) Volatile.Write(ref s_layoutCallbackQueued, 0);
            }
        }

        internal PdfUnderstandingPageResult Complete() {
            // Claim any queued work that did not start, so synchronous reads can finish on a busy pool.
            TryRun();
            try {
                return _completion!.Task.GetAwaiter().GetResult();
            } finally {
                // A stale queued callback holds neither spans nor completed results.
                _completion = null;
            }
        }

        private void TryRun() {
            Func<PdfUnderstandingPageResult>? layout = Interlocked.Exchange(ref _layout, null);
            if (layout is null) return;
            TaskCompletionSource<PdfUnderstandingPageResult> completion = _completion!;
            PdfUnderstandingPageResult result;
            try {
                result = layout();
            } catch (Exception exception) {
                completion.SetException(exception);
                return;
            }
            completion.SetResult(result);
        }
    }
}
