using System.Runtime.ExceptionServices;

namespace OfficeIMO.Pdf;

/// <summary>
/// Reads the pages of one document on a few threads and returns the results in page order. Every page read keeps
/// its own budgets and caches, and the document's shared caches are safe for concurrent readers, so each page gives
/// the same result as a sequential read. The outcome also matches a sequential read: the first failing page in page
/// order decides the exception, and later pages are not started once an earlier page has failed.
/// </summary>
internal static class PdfPageParallelReader {
    /// <summary>Fewer pages than this are read on the calling thread; starting workers costs more than it saves.</summary>
    internal const int MinimumPagesForParallelRead = 4;

    /// <summary>The number of threads used when the load options leave it to the reader.</summary>
    internal const int DefaultMaximumDegreeOfParallelism = 4;

    internal static int ResolveDegree(int? configured, int pageCount) {
        if (pageCount < MinimumPagesForParallelRead) return 1;
        int degree = configured ?? Math.Min(DefaultMaximumDegreeOfParallelism, Environment.ProcessorCount);
        return Math.Max(1, Math.Min(degree, pageCount));
    }

    internal static T[] Read<T>(
        IReadOnlyList<PdfReadPage> pages,
        int degree,
        Func<PdfReadPage, CancellationToken, T> read,
        CancellationToken cancellationToken) =>
        Read(pages.Count, degree, (index, token) => read(pages[index], token), cancellationToken);

    /// <summary>Reads <paramref name="count"/> page selections by their position, which is also the order of the results.</summary>
    internal static T[] Read<T>(
        int count,
        int degree,
        Func<int, CancellationToken, T> read,
        CancellationToken cancellationToken) {
        var results = new T[count];
        if (degree <= 1 || count < MinimumPagesForParallelRead) {
            for (int index = 0; index < count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                results[index] = read(index, cancellationToken);
            }
            return results;
        }

        var done = new bool[count];
        var failures = new ExceptionDispatchInfo?[count];
        int next = -1;
        int firstFailure = int.MaxValue;
        int callingThread = Environment.CurrentManagedThreadId;

        void Work() {
            while (true) {
                int index = Interlocked.Increment(ref next);
                // Pages are taken in order, so once an earlier page failed no later page needs reading.
                if (index >= count || index > Volatile.Read(ref firstFailure)) return;
                try {
                    cancellationToken.ThrowIfCancellationRequested();
                    results[index] = read(index, cancellationToken);
                    done[index] = true;
                } catch (OfficeLimitExceededException exception) when (
                    PdfReadLimit.IsCallStackExhaustion(exception) && Environment.CurrentManagedThreadId != callingThread) {
                    // A worker thread can have a smaller stack than the caller. The calling thread reads this page
                    // again below, so deep nesting fails or succeeds exactly as it does in a sequential read.
                } catch (Exception exception) {
                    failures[index] = ExceptionDispatchInfo.Capture(exception);
                    int seen = Volatile.Read(ref firstFailure);
                    while (index < seen) {
                        int previous = Interlocked.CompareExchange(ref firstFailure, index, seen);
                        if (previous == seen) break;
                        seen = previous;
                    }
                }
            }
        }

        var workers = new Task[degree - 1];
        for (int worker = 0; worker < workers.Length; worker++) {
            workers[worker] = Task.Factory.StartNew(Work, CancellationToken.None,
                TaskCreationOptions.DenyChildAttach, TaskScheduler.Default);
        }
        Work();
        // Workers check the token themselves; waiting must not return while one still writes results.
        Task.WaitAll(workers, CancellationToken.None);

        // Completes the read in page order: the first failure wins, and a page a worker could not finish is read here.
        for (int index = 0; index < count; index++) {
            failures[index]?.Throw();
            if (done[index]) continue;
            cancellationToken.ThrowIfCancellationRequested();
            results[index] = read(index, cancellationToken);
        }
        return results;
    }
}
