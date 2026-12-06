namespace OfficeIMO.Odbc {

    // DbaClientX retains the opening token to interrupt native work during both execution and row reads.
    internal sealed class StatementCancellation : IDisposable {
        private readonly object _gate = new();
        private readonly CancellationTokenSource _source = new();
        private readonly Timer _timer;
        private long? _deadline;
        private bool _timedOut;

        internal StatementCancellation() {
            _timer = new Timer(static state => ((StatementCancellation)state!).OnDeadline(), this, Timeout.Infinite, Timeout.Infinite);
        }

        internal CancellationToken Token => _source.Token;

        internal void Begin(int timeoutSeconds) {
            lock (_gate) {
                int milliseconds = timeoutSeconds * 1000;
                _deadline = Environment.TickCount64 + milliseconds;
                _timer.Change(milliseconds, Timeout.Infinite);
            }
        }

        internal void End() {
            lock (_gate) {
                _deadline = null;
                _timer.Change(Timeout.Infinite, Timeout.Infinite);
            }
        }

        internal void Cancel() {
            lock (_gate) {
                if (_deadline is long deadline && !_source.IsCancellationRequested) {
                    _timedOut = Environment.TickCount64 >= deadline;
                    _source.Cancel();
                }
            }
        }

        private void OnDeadline() {
            lock (_gate) {
                if (_deadline is not long deadline || _source.IsCancellationRequested) return;
                long remaining = deadline - Environment.TickCount64;
                // A callback queued for the previous read must respect the current operation's deadline.
                if (remaining > 0) {
                    _timer.Change(remaining, Timeout.Infinite);
                    return;
                }
                _timedOut = true;
                _source.Cancel();
            }
        }

        internal short Report(DriverHandle handle) => _timedOut
            ? handle.Fail("HYT00", "Query execution deadline expired.")
            : handle.Fail("HY008", "Statement operation canceled.");

        public void Dispose() {
            lock (_gate) {
                _deadline = null;
                _timer.Dispose();
                _source.Dispose();
            }
        }
    }
}
