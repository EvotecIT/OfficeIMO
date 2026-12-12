using System.Diagnostics;

namespace OfficeIMO.Bibliography.Tests;

internal static class BibliographyCancellationTest {
    /// <summary>Asserts that a running operation stops when it is cancelled. A fixed delay would miss a machine that finishes sooner,
    /// so the operation is timed first and then cancelled partway through, earlier on each attempt it still completes.</summary>
    internal static void AssertObserved(Action<CancellationToken> operation) {
        using var uncancelled = new CancellationTokenSource();
        var watch = Stopwatch.StartNew();
        operation(uncancelled.Token);
        long duration = watch.ElapsedTicks;

        for (int attempt = 0; attempt < 10; attempt++) {
            duration /= 2;
            using var cancellation = new CancellationTokenSource();
            using var started = new ManualResetEventSlim();
            var cancellationThread = new Thread(() => {
                started.Wait();
                var elapsed = Stopwatch.StartNew();
                while (elapsed.ElapsedTicks < duration) Thread.Yield();
                cancellation.Cancel();
            }) { IsBackground = true };
            cancellationThread.Start();

            try {
                started.Set();
                operation(cancellation.Token);
            } catch (OperationCanceledException) {
                return;
            } finally {
                cancellationThread.Join();
            }
        }
        Assert.Fail("The operation completed every time although it was cancelled while running.");
    }
}
