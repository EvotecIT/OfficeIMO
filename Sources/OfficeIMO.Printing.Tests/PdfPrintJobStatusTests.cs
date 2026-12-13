namespace OfficeIMO.Printing.Tests;

/// <summary>Job states read from each transport map onto the same shared states.</summary>
public sealed class PdfPrintJobStatusTests {
    [Theory]
    [InlineData(0x80000000u, PrintJobState.Unknown)]
    [InlineData(0u, PrintJobState.Pending)]
    [InlineData(0x8u, PrintJobState.Processing)]                 // spooling
    [InlineData(0x10u | 0x4000u, PrintJobState.Processing)]      // printing, rendering locally
    [InlineData(0x1u, PrintJobState.Held)]                       // paused
    [InlineData(0x10u | 0x40u, PrintJobState.Stopped)]           // printing but out of paper
    [InlineData(0x2u | 0x400u, PrintJobState.Stopped)]           // error needing intervention
    [InlineData(0x80u, PrintJobState.Completed)]                 // printed
    [InlineData(0x1000u | 0x2000u, PrintJobState.Completed)]     // sent to the printer and retained
    [InlineData(0x4u | 0x10u, PrintJobState.Canceled)]           // deleting while printing
    public void WindowsSpoolerStatusBitsMapToSharedStates(uint status, PrintJobState expected) {
        (PrintJobState state, IReadOnlyList<string> reasons) = WindowsJobStatus.Map(status);
        Assert.Equal(expected, state);
        Assert.Equal(System.Numerics.BitOperations.PopCount(status), reasons.Count);
    }

    [Theory]
    [InlineData(77, PrintJobState.Unknown, false)]
    [InlineData(3, PrintJobState.Pending, false)]
    [InlineData(4, PrintJobState.Held, false)]
    [InlineData(5, PrintJobState.Processing, false)]
    [InlineData(6, PrintJobState.Stopped, false)]
    [InlineData(7, PrintJobState.Canceled, true)]
    [InlineData(8, PrintJobState.Aborted, true)]
    [InlineData(9, PrintJobState.Completed, true)]
    public void IppJobStatesMapOneToOne(int ipp, PrintJobState expected, bool terminal) {
        PrintJobStatus status = IppPdfPrinter.MapJob("ipp://printer/ipp/print", "7",
            new IppJobInfo(7, (IppJobState)ipp) { StateReasons = ["job-printing"], StateMessage = "Printing" });
        Assert.Equal(expected, status.State);
        Assert.Equal(terminal, status.IsTerminal);
        Assert.Equal(["job-printing"], status.StateReasons);
        Assert.Equal("Printing", status.StateMessage);
    }

    [Fact]
    public async Task WaitingPassesTheDeadlineToEachQueryAndRejectsLateResults() {
        // A query that honours its token ends at the deadline.
        var stalled = new FakeService(async token => {
            await Task.Delay(Timeout.Infinite, token);
            throw new InvalidOperationException();
        });
        await Assert.ThrowsAsync<TimeoutException>(() => stalled.WaitForJobAsync("queue", "1", TimeSpan.FromMilliseconds(150)));

        // A query that checks its token before going asynchronous, as PrintService does, also ends with the timeout
        // when the remaining wait is below the timer resolution and the deadline token is already canceled.
        var eager = new FakeService(token => {
            token.ThrowIfCancellationRequested();
            return Task.FromResult(new PrintJobStatus("queue", "1", PrintJobState.Processing));
        });
        await Assert.ThrowsAsync<TimeoutException>(() => eager.WaitForJobAsync("queue", "1", TimeSpan.FromTicks(5_000)));

        // A terminal answer that arrives after the deadline is not accepted.
        var late = new FakeService(async _ => {
            await Task.Delay(300);
            return new PrintJobStatus("queue", "1", PrintJobState.Completed);
        });
        await Assert.ThrowsAsync<TimeoutException>(() => late.WaitForJobAsync("queue", "1", TimeSpan.FromMilliseconds(100)));

        // Caller cancellation stays distinct from the deadline.
        using var canceled = new CancellationTokenSource(TimeSpan.FromMilliseconds(100));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => stalled.WaitForJobAsync("queue", "1", TimeSpan.FromMinutes(5), cancellationToken: canceled.Token));

        // A query that ignores its token cannot hold the wait open past the deadline, and caller cancellation still wins over it.
        var unresponsive = new FakeService(_ => new TaskCompletionSource<PrintJobStatus>().Task);
        await WithinSeconds(Assert.ThrowsAsync<TimeoutException>(() => unresponsive.WaitForJobAsync("queue", "1", TimeSpan.FromMilliseconds(100))));
        using var canceledUnresponsive = new CancellationTokenSource(TimeSpan.FromMilliseconds(100));
        Exception canceledError = await WithinSeconds(Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            unresponsive.WaitForJobAsync("queue", "1", TimeSpan.FromMinutes(5), cancellationToken: canceledUnresponsive.Token)));
        Assert.IsNotType<TimeoutException>(canceledError);

        var pending = new FakeService(_ => Task.FromResult(new PrintJobStatus("queue", "1", PrintJobState.Processing)));
        TimeoutException timeout = await Assert.ThrowsAsync<TimeoutException>(() => pending.WaitForJobAsync("queue", "1", TimeSpan.FromMilliseconds(150), TimeSpan.FromMilliseconds(20)));
        Assert.Contains("Processing", timeout.Message);
    }

    private static async Task<T> WithinSeconds<T>(Task<T> wait) {
        Assert.Same(wait, await Task.WhenAny(wait, Task.Delay(TimeSpan.FromSeconds(10))));
        return await wait;
    }

    private sealed class FakeService(Func<CancellationToken, Task<PrintJobStatus>> query) : IPrintService {
        public Task<PrintJobStatus> GetJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) => query(cancellationToken);
        public Task<IReadOnlyList<PrinterInfo>> GetPrintersAsync(CancellationToken cancellationToken = default) => throw new NotSupportedException();
        public Task<PrinterCapabilities> GetCapabilitiesAsync(string printerName, CancellationToken cancellationToken = default) => throw new NotSupportedException();
        public Task<PrintPreflight> PreflightAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default) => throw new NotSupportedException();
        public Task<PrintSubmission> SubmitAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default) => throw new NotSupportedException();
        public Task<PrinterStatus> GetPrinterStatusAsync(string printerName, CancellationToken cancellationToken = default) => throw new NotSupportedException();
        public Task<PrintJobStatus> CancelJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) => throw new NotSupportedException();
    }
}
