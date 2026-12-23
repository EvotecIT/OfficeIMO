namespace OfficeIMO.Pdf;

/// <summary>Publishes one completed read result while keeping callers' waits cancellable.</summary>
internal sealed class PdfReadCache<T> {
    // The cache is never exposed, so it is its own lock; a separate lock object per cache added up across pages.
    private T _value = default!;
    private int _initialized;

    internal PdfReadCache() { }

    internal PdfReadCache(T value) {
        _value = value;
        _initialized = 1;
    }

    internal bool TryGet(out T value) {
        bool initialized = Volatile.Read(ref _initialized) != 0;
        value = _value;
        return initialized;
    }

    /// <summary>Retries failed or cancelled initialization; only successful results enter the cache.</summary>
    internal T GetOrCreate<TState>(TState state, Func<TState, CancellationToken, T> factory, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (Volatile.Read(ref _initialized) != 0) return _value;

        while (!Monitor.TryEnter(this, millisecondsTimeout: 25)) {
            cancellationToken.ThrowIfCancellationRequested();
        }
        try {
            cancellationToken.ThrowIfCancellationRequested();
            if (_initialized == 0) {
                T value = factory(state, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                _value = value;
                Volatile.Write(ref _initialized, 1);
            }
            return _value;
        } finally {
            Monitor.Exit(this);
        }
    }
}
