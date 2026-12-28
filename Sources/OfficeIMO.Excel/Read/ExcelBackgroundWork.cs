namespace OfficeIMO.Excel {
    /// <summary>
    /// Work offered to the thread pool that its owner takes back when no pool thread has started it. On a busy host
    /// or with a full thread pool, a reader then does the work itself instead of waiting to be scheduled.
    /// </summary>
    internal sealed class ExcelBackgroundWork<T> {
        // Dropped when the work is claimed: a full pool keeps the queued callback, which must not keep worksheet buffers alive.
        private Func<T>? _work;
        private readonly Task<T> _task;
        private int _claimed;
        private bool _withdrawn;

        internal ExcelBackgroundWork(Func<T> work) {
            _work = work;
            _task = Task.Run(() => TryClaim() ? TakeWork()() : default!, CancellationToken.None);
        }

        private ExcelBackgroundWork(T result) {
            _task = Task.FromResult(result);
            _claimed = 1;
        }

        internal static ExcelBackgroundWork<T> FromResult(T result) => new(result);

        private Func<T> TakeWork() {
            Func<T> work = _work!;
            _work = null;
            return work;
        }

        private bool TryClaim() => Interlocked.CompareExchange(ref _claimed, 1, 0) == 0;

        /// <summary>
        /// Returns the result, running the work on this thread when no other thread has started it. Everything the
        /// work waits for must already be complete. Only the owner calls this, once.
        /// </summary>
        internal T GetResult() {
            if (!TryClaim()) return _task.GetAwaiter().GetResult();
            _withdrawn = true;
            return TakeWork()();
        }

        /// <summary>Withdraws the work when no thread has started it.</summary>
        internal bool TryWithdraw() {
            if (!TryClaim()) return false;
            _work = null;
            return _withdrawn = true;
        }

        /// <summary>
        /// Withdraws work that has not started, or waits for it to end and returns its result. The default value means
        /// that it was withdrawn, already taken back or failed; its error is not reported.
        /// </summary>
        internal T? Join() {
            if (_withdrawn || TryWithdraw()) return default;
            try { return _task.GetAwaiter().GetResult(); } catch (Exception) { return default; }
        }
    }

    internal static class ExcelBackgroundWork {
        // A pool thread normally starts within microseconds; past this the pool is full or the host is busy.
        private const int StartGraceMilliseconds = 10;

        /// <summary>
        /// Runs a pass its reader depends on for the length of a large worksheet. The thread pool gets it first, so the
        /// pass reuses that thread's pooled buffers. When no pool thread starts it in time, a thread of its own does,
        /// so the reader never waits for busy or blocked pool threads.
        /// </summary>
        internal static Task StartRequired(Action work) => StartRequired(() => {
            work();
            return true;
        });

        /// <inheritdoc cref="StartRequired(Action)"/>
        internal static Task<T> StartRequired<T>(Func<T> work) {
            int claimed = 0;
            Func<T>? pending = work;
            var completion = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
            void Run() {
                if (Interlocked.CompareExchange(ref claimed, 1, 0) != 0) return;
                Func<T> run = pending!;
                pending = null;
                try {
                    completion.SetResult(run());
                } catch (Exception exception) {
                    completion.SetException(exception);
                }
            }
            Task.Run(Run, CancellationToken.None);
            var spinner = new SpinWait();
            long start = System.Diagnostics.Stopwatch.GetTimestamp();
            while (Volatile.Read(ref claimed) == 0) {
                if (System.Diagnostics.Stopwatch.GetTimestamp() - start >= StartGraceMilliseconds * System.Diagnostics.Stopwatch.Frequency / 1000) {
                    try {
                        new Thread(Run) { IsBackground = true, Name = "OfficeIMO worksheet reader" }.Start();
                    } catch (Exception exception) when (exception is OutOfMemoryException or ThreadStartException) {
                        // Without another thread the queued work still runs, as soon as the pool gets to it.
                    }
                    break;
                }
                spinner.SpinOnce();
            }
            return completion.Task;
        }
    }
}
