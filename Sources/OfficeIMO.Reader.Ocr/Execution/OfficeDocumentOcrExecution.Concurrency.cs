namespace OfficeIMO.Reader;

public static partial class OfficeDocumentOcrExecutionExtensions {
    /// <summary>
    /// Keeps an engine that ignores cancellation from getting more work, while one that stops after a timeout goes on with
    /// the remaining candidates.
    /// </summary>
    private sealed class TimedOutOcrOperationTracker {
        private static readonly TimeSpan SettlementTime = TimeSpan.FromSeconds(2);
        private readonly object _lock = new();
        private Task _settlement = Task.CompletedTask;
        private bool _abandoned;

        /// <summary>Records a call that timed out, with the task that ends when the engine stopped, if it had started.</summary>
        internal void MarkTimedOut(Task? settlement) {
            lock (_lock) {
                if (settlement == null) _abandoned = true;
                else _settlement = Task.WhenAll(_settlement, settlement);
            }
        }

        /// <summary>
        /// Gives the calls that timed out a moment to stop, also those that time out during the wait. Returns false when one is
        /// still running.
        /// </summary>
        internal async Task<bool> WaitUntilSettledAsync(TimeSpan remaining, CancellationToken cancellationToken) {
            Task? deadline = null;
            while (true) {
                Task settlement;
                lock (_lock) {
                    if (_abandoned) return false;
                    settlement = _settlement;
                    if (settlement.IsCompleted) return true;
                    if (remaining <= TimeSpan.Zero) return false;
                    if (deadline?.IsCompleted == true) {
                        _abandoned = true;
                        return false;
                    }
                }
                deadline ??= Task.Delay(remaining < SettlementTime ? remaining : SettlementTime, cancellationToken);
                await Task.WhenAny(settlement, deadline).ConfigureAwait(false);
                cancellationToken.ThrowIfCancellationRequested();
            }
        }
    }
}
