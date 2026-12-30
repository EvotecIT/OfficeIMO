namespace OfficeIMO.Pdf;

/// <summary>Shared cancellation-aware work budget for semantic reconstruction.</summary>
internal sealed class PdfUnderstandingWorkBudget {
    private readonly CancellationToken _cancellationToken;
    private readonly long _maximum;
    private readonly string _limitName;
    private long _consumed;
    private int _operationCompleted;

    internal PdfUnderstandingWorkBudget(long maximum, CancellationToken cancellationToken,
        string limitName = nameof(PdfUnderstandingPipelineOptions.MaxWorkUnitsPerPage)) {
#pragma warning disable CA1512 // ThrowIfNegativeOrZero is unavailable on every target framework.
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximum);
#pragma warning restore CA1512
        _maximum = maximum;
        _limitName = limitName;
        _cancellationToken = cancellationToken;
        _cancellationToken.ThrowIfCancellationRequested();
    }

    internal long Maximum => _maximum;
    internal long Consumed => _consumed;
    /// <summary>True once a charge was refused, until the budget is restarted.</summary>
    internal bool IsExhausted { get; private set; }
    internal CancellationToken CancellationToken => Volatile.Read(ref _operationCompleted) == 0
        ? _cancellationToken
        : CancellationToken.None;

    internal void Consume(long units = 1) {
#pragma warning disable CA1512 // ThrowIfNegativeOrZero is unavailable on every target framework.
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(units);
#pragma warning restore CA1512
        if (Volatile.Read(ref _operationCompleted) != 0) return;
        ThrowIfCancellationRequested();
        long next;
        try {
            next = checked(_consumed + units);
        } catch (OverflowException) {
            IsExhausted = true;
            throw PdfReadLimit.Exceeded(_limitName, _maximum, long.MaxValue);
        }
        if (next > _maximum) {
            IsExhausted = true;
            throw PdfReadLimit.Exceeded(_limitName, _maximum, next);
        }
        _consumed = next;
    }

    /// <summary>Returns to an earlier count, for work that is discarded and done again.</summary>
    internal void Rewind(long consumed) => _consumed = Math.Min(_consumed, Math.Max(0L, consumed));

    internal void Restart() {
        _consumed = 0;
        IsExhausted = false;
    }

    internal void ThrowIfCancellationRequested() {
        if (Volatile.Read(ref _operationCompleted) == 0) {
            _cancellationToken.ThrowIfCancellationRequested();
        }
    }

    /// <summary>Detaches retained lazy projections from the completed read operation's token and one-time work budget.</summary>
    internal void CompleteOperation() => Volatile.Write(ref _operationCompleted, 1);
}
