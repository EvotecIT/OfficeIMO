namespace OfficeIMO.Pdf;

/// <summary>
/// A single-threaded memo of recently used entries, held in two generations of at most a fixed count each. Both
/// dictionaries are sized up front and never grow, so a cache that sees thousands of distinct keys in one document
/// keeps its arrays small instead of regrowing them onto the large object heap, which costs full collections.
/// When the current generation fills it becomes the previous one; a hit there moves the entry forward, so entries
/// still in use survive the turnover.
/// </summary>
internal sealed class PdfRecentEntryCache<TKey, TValue> where TKey : notnull {
    private readonly int _limit;
    private Dictionary<TKey, TValue> _current;
    private Dictionary<TKey, TValue> _previous;

    internal PdfRecentEntryCache(int limit, IEqualityComparer<TKey>? comparer = null) {
        _limit = limit;
        _current = new Dictionary<TKey, TValue>(limit, comparer);
        _previous = new Dictionary<TKey, TValue>(limit, comparer);
    }

    internal bool TryGetValue(TKey key, out TValue value) {
        if (_current.TryGetValue(key, out value!)) return true;
        if (!_previous.TryGetValue(key, out value!)) return false;
        Set(key, value);
        return true;
    }

    internal void Set(TKey key, TValue value) {
        if (_current.Count >= _limit) {
            Dictionary<TKey, TValue> emptied = _previous;
            emptied.Clear();
            _previous = _current;
            _current = emptied;
        }
        _current[key] = value;
    }

    internal void Clear() {
        _current.Clear();
        _previous.Clear();
    }
}
