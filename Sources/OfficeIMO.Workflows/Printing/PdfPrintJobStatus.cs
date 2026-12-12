namespace OfficeIMO.Workflows;

/// <summary>State of a submitted print job, reported the same way by every transport.</summary>
public enum PdfPrintJobState {
    /// <summary>Waiting to be processed.</summary>
    Pending,
    /// <summary>Held or paused, and not yet eligible for processing.</summary>
    Held,
    /// <summary>Being processed, spooled or printed.</summary>
    Processing,
    /// <summary>Processing stopped, usually because the printer needs attention. See the state reasons.</summary>
    Stopped,
    /// <summary>Canceled by a user or operator. Terminal.</summary>
    Canceled,
    /// <summary>Aborted by the printer or spooler. Terminal.</summary>
    Aborted,
    /// <summary>Finished; the printer or spooler considers the job delivered. Terminal.</summary>
    Completed,
    /// <summary>The queue no longer reports the job: it finished and was purged, was deleted, or never existed. Terminal.</summary>
    Removed,
    /// <summary>The device did not report a recognized state.</summary>
    Unknown
}

/// <summary>A job's state as reported by its queue or printer.</summary>
/// <param name="PrinterName">The printer name or URI the job was submitted to.</param>
/// <param name="JobId">The receipt's job identifier.</param>
/// <param name="State">Current state.</param>
public sealed record PdfPrintJobStatus(string PrinterName, string JobId, PdfPrintJobState State) {
    /// <summary>Machine-readable reasons, such as <c>job-printing</c>, <c>media-empty</c> or <c>paused</c>.</summary>
    public IReadOnlyList<string> StateReasons { get; init; } = [];
    /// <summary>Human-readable status text from the printer or spooler.</summary>
    public string? StateMessage { get; init; }
    /// <summary>The printer's own state when the job was read, such as <c>media-empty</c> while the job waits; set by
    /// <see cref="PdfPrinterServiceExtensions.WatchJobAsync"/>, otherwise null.</summary>
    public PdfPrinterStatus? Printer { get; init; }
    /// <summary>True for canceled, aborted, completed and removed jobs, whose state no longer changes.</summary>
    public bool IsTerminal => State is PdfPrintJobState.Canceled or PdfPrintJobState.Aborted or PdfPrintJobState.Completed or PdfPrintJobState.Removed;
}

/// <summary>Operations composed from the <see cref="IPdfPrinterService"/> members.</summary>
public static partial class PdfPrinterServiceExtensions {
    /// <summary>Polls a submitted job until it reaches a terminal state.</summary>
    /// <param name="printers">Printer service the job was submitted through.</param>
    /// <param name="printerName">The receipt's <see cref="PdfPrintSubmission.PrinterName"/>.</param>
    /// <param name="jobId">The receipt's <see cref="PdfPrintSubmission.JobId"/>.</param>
    /// <param name="timeout">Longest wait, or <see cref="Timeout.InfiniteTimeSpan"/>.</param>
    /// <param name="pollInterval">Delay between queries; defaults to one second.</param>
    /// <param name="cancellationToken">Stops waiting; the job is not canceled.</param>
    /// <returns>The job in its terminal state.</returns>
    /// <exception cref="TimeoutException">The job was not terminal when the timeout elapsed.</exception>
    public static async Task<PdfPrintJobStatus> WaitForJobAsync(this IPdfPrinterService printers, string printerName, string jobId, TimeSpan timeout,
        TimeSpan? pollInterval = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(printers);
        TimeSpan interval = PrintJobPolling.Interval(timeout, pollInterval);
        return await PrintJobPolling.WaitAsync(token => printers.GetJobAsync(printerName, jobId, token), status => status.IsTerminal,
            status => status.State.ToString(), jobId, timeout, interval, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Follows a submitted job: yields its first status, then each change of the job or of the printer it waits on, and ends after the
    /// terminal status. It polls like <see cref="WaitForJobAsync"/> and reads the printer's state with each poll, so a job held up by
    /// <c>media-empty</c> or a paused queue shows why in <see cref="PdfPrintJobStatus.Printer"/>.
    /// </summary>
    /// <param name="printers">Printer service the job was submitted through.</param>
    /// <param name="printerName">The receipt's <see cref="PdfPrintSubmission.PrinterName"/>.</param>
    /// <param name="jobId">The receipt's <see cref="PdfPrintSubmission.JobId"/>.</param>
    /// <param name="timeout">Longest wait for the terminal status, or <see cref="Timeout.InfiniteTimeSpan"/>.</param>
    /// <param name="pollInterval">Delay between queries; defaults to one second.</param>
    /// <param name="cancellationToken">Stops following; the job is not canceled.</param>
    /// <exception cref="TimeoutException">The job was not terminal when the timeout elapsed.</exception>
    public static IAsyncEnumerable<PdfPrintJobStatus> WatchJobAsync(this IPdfPrinterService printers, string printerName, string jobId, TimeSpan timeout,
        TimeSpan? pollInterval = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(printers);
        TimeSpan interval = PrintJobPolling.Interval(timeout, pollInterval);
        var printerQueries = new PrinterStatusReader(printers, printerName);
        return PrintJobPolling.WatchAsync(async token => {
                PdfPrintJobStatus job = await printers.GetJobAsync(printerName, jobId, token).ConfigureAwait(false);
                return job with { Printer = await printerQueries.ReadAsync(token).ConfigureAwait(false) };
            }, status => status.IsTerminal, status => status.State.ToString(), PrintStatusComparer.Instance, jobId, timeout, interval, cancellationToken);
    }

    /// <summary>Follows a printer's state: yields the current status, then each change, until <paramref name="cancellationToken"/> is canceled.</summary>
    /// <param name="printers">Printer service.</param>
    /// <param name="printerName">Installed queue name, or an <c>ipp://</c> or <c>ipps://</c> printer URI.</param>
    /// <param name="pollInterval">Delay between queries; defaults to five seconds.</param>
    /// <param name="cancellationToken">Ends the stream.</param>
    public static IAsyncEnumerable<PdfPrinterStatus> WatchPrinterAsync(this IPdfPrinterService printers, string printerName, TimeSpan? pollInterval = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(printers);
        TimeSpan interval = PrintJobPolling.Interval(Timeout.InfiniteTimeSpan, pollInterval ?? TimeSpan.FromSeconds(5));
        return PrintJobPolling.WatchAsync(token => printers.GetPrinterStatusAsync(printerName, token), _ => false, status => status.State.ToString(),
            PrintStatusComparer.Instance, printerName, Timeout.InfiniteTimeSpan, interval, cancellationToken);
    }

    /// <summary>Reads the printer's state alongside a job, and stops asking once the printer cannot report it.</summary>
    private sealed class PrinterStatusReader {
        private readonly IPdfPrinterService _printers;
        private readonly string _printerName;
        private bool _unavailable;

        public PrinterStatusReader(IPdfPrinterService printers, string printerName) {
            _printers = printers;
            _printerName = printerName;
        }

        public async Task<PdfPrinterStatus?> ReadAsync(CancellationToken token) {
            if (_unavailable) return null;
            try {
                return await _printers.GetPrinterStatusAsync(_printerName, token).ConfigureAwait(false);
            } catch (Exception error) when (error is NotSupportedException or PlatformNotSupportedException or IppException or IOException) {
                // The job's own state is still reported; the printer's is left out from now on.
                _unavailable = true;
                return null;
            }
        }
    }
}

/// <summary>Compares statuses by what a watcher sees: state, reasons, message and the printer's state.</summary>
internal sealed class PrintStatusComparer : IEqualityComparer<PdfPrintJobStatus>, IEqualityComparer<PdfPrinterStatus> {
    internal static PrintStatusComparer Instance { get; } = new();

    public bool Equals(PdfPrintJobStatus? x, PdfPrintJobStatus? y) => x is null || y is null ? ReferenceEquals(x, y)
        : x.State == y.State && x.StateReasons.SequenceEqual(y.StateReasons) && x.StateMessage == y.StateMessage && Equals(x.Printer, y.Printer);

    public bool Equals(PdfPrinterStatus? x, PdfPrinterStatus? y) => x is null || y is null ? ReferenceEquals(x, y)
        : x.State == y.State && x.StateReasons.SequenceEqual(y.StateReasons) && x.StateMessage == y.StateMessage && x.IsAcceptingJobs == y.IsAcceptingJobs;

    public int GetHashCode(PdfPrintJobStatus status) => (int)status.State;
    public int GetHashCode(PdfPrinterStatus status) => (int)status.State;
}

/// <summary>Polls a job query until it reports a terminal state, bounding every query by the remaining wait.</summary>
internal static class PrintJobPolling {
    /// <summary>Validates the wait arguments and returns the poll interval (one second by default).</summary>
    public static TimeSpan Interval(TimeSpan timeout, TimeSpan? pollInterval) {
        if (timeout < TimeSpan.Zero && timeout != Timeout.InfiniteTimeSpan) throw new ArgumentOutOfRangeException(nameof(timeout));
        TimeSpan interval = pollInterval ?? TimeSpan.FromSeconds(1);
        if (interval <= TimeSpan.Zero || interval > TimeSpan.FromHours(1)) throw new ArgumentOutOfRangeException(nameof(pollInterval));
        return interval;
    }

    /// <summary>
    /// Queries until <paramref name="isTerminal"/> holds and returns that result. Each query receives a token that expires at the deadline,
    /// and the wait stops at the deadline even when a query ignores its token; a query that expires, or a terminal answer that arrives after
    /// the deadline, raises <see cref="TimeoutException"/>. Caller cancellation raises <see cref="OperationCanceledException"/>.
    /// </summary>
    public static async Task<T> WaitAsync<T>(Func<CancellationToken, Task<T>> query, Func<T, bool> isTerminal, Func<T, string> describe,
        string jobId, TimeSpan timeout, TimeSpan interval, CancellationToken cancellationToken) where T : class {
        T? last = null;
        await foreach (T result in WatchAsync(query, isTerminal, describe, null, jobId, timeout, interval, cancellationToken).ConfigureAwait(false)) last = result;
        return last!;
    }

    /// <summary>
    /// Queries until <paramref name="isTerminal"/> holds, yielding the first result and then each one <paramref name="same"/> considers
    /// changed (every result when it is null), the terminal result included. Deadlines and cancellation behave as in <see cref="WaitAsync"/>.
    /// </summary>
    public static async IAsyncEnumerable<T> WatchAsync<T>(Func<CancellationToken, Task<T>> query, Func<T, bool> isTerminal, Func<T, string> describe,
        IEqualityComparer<T>? same, string jobId, TimeSpan timeout, TimeSpan interval,
        [System.Runtime.CompilerServices.EnumeratorCancellation] CancellationToken cancellationToken) where T : class {
        bool bounded = timeout != Timeout.InfiniteTimeSpan;
        var clock = System.Diagnostics.Stopwatch.StartNew();
        string? lastState = null;
        T? previous = null;
        while (true) {
            T result = await QueryAsync(query, describe, jobId, timeout, bounded, clock, lastState, cancellationToken).ConfigureAwait(false);
            bool terminal = isTerminal(result);
            if (previous is null || same is null || terminal || !same.Equals(previous, result)) yield return result;
            if (terminal) yield break;
            previous = result;
            lastState = describe(result);
            TimeSpan delay = interval;
            if (bounded) {
                TimeSpan remaining = timeout - clock.Elapsed;
                if (remaining <= TimeSpan.Zero) throw Expired(jobId, timeout, lastState);
                if (remaining < delay) delay = remaining;
            }
            await Task.Delay(delay, cancellationToken).ConfigureAwait(false);
        }
    }

    private static async Task<T> QueryAsync<T>(Func<CancellationToken, Task<T>> query, Func<T, string> describe, string jobId, TimeSpan timeout, bool bounded,
        System.Diagnostics.Stopwatch clock, string? lastState, CancellationToken cancellationToken) {
        if (!bounded) return await query(cancellationToken).ConfigureAwait(false);
        TimeSpan remaining = timeout - clock.Elapsed;
        if (remaining <= TimeSpan.Zero) throw Expired(jobId, timeout, lastState);
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        deadline.CancelAfter(remaining);
        Task<T> pending;
        try {
            pending = query(deadline.Token);
        } catch (Exception error) {
            // A query may check its token before going asynchronous; a deadline shorter than the timer resolution
            // is already canceled here, and that must still surface as the timeout below.
            pending = Task.FromException<T>(error);
        }
        if (!pending.IsCompleted) {
            using var stopTimer = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            Task timer = Task.Delay(remaining, stopTimer.Token);
            if (await Task.WhenAny(pending, timer).ConfigureAwait(false) != pending) {
                // The query ignored its token. Stop waiting for it, but observe its eventual failure.
                _ = pending.ContinueWith(static task => _ = task.Exception, CancellationToken.None,
                    TaskContinuationOptions.OnlyOnFaulted | TaskContinuationOptions.ExecuteSynchronously, TaskScheduler.Default);
                cancellationToken.ThrowIfCancellationRequested();
                throw Expired(jobId, timeout, lastState);
            }
            stopTimer.Cancel();
        }
        T result;
        try {
            result = await pending.ConfigureAwait(false);
        } catch (OperationCanceledException error) when (!cancellationToken.IsCancellationRequested && deadline.IsCancellationRequested) {
            throw Expired(jobId, timeout, lastState, error);
        }
        if (clock.Elapsed > timeout) throw Expired(jobId, timeout, describe(result));
        return result;
    }

    private static TimeoutException Expired(string jobId, TimeSpan timeout, string? state, Exception? inner = null) =>
        new(state is null ? $"Job {jobId} did not report a terminal state within {timeout}." : $"Job {jobId} was still {state} after {timeout}.", inner);
}
