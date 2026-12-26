namespace OfficeIMO.Pdf;

/// <summary>
/// A single-threaded memo of recently used entries, held in two generations of at most a fixed count each. A cache
/// starts with a small table, enough for a short document, and moves once to one sized for the full count that never
/// grows. So a cache that sees thousands of distinct keys in one document keeps its arrays small instead of regrowing
/// them onto the large object heap, which costs full collections. A cache that is never written allocates nothing. When the current generation fills it becomes the
/// previous one; a hit there moves the entry forward, so entries still in use survive the turnover.
/// </summary>
internal sealed class PdfRecentEntryCache<TKey, TValue> where TKey : notnull {
    private readonly int _limit;
    private readonly int _initialSize;
    private readonly IEqualityComparer<TKey>? _comparer;
    private Dictionary<TKey, TValue>? _current;
    private Dictionary<TKey, TValue>? _previous;
    private bool _fullSize;

    internal PdfRecentEntryCache(int limit, IEqualityComparer<TKey>? comparer = null) {
        _limit = limit;
        _initialSize = Math.Max(1, limit / 8);
        _comparer = comparer;
    }

    internal bool TryGetValue(TKey key, out TValue value) {
        if (_current == null) {
            value = default!;
            return false;
        }
        if (_current.TryGetValue(key, out value!)) return true;
        if (_previous == null || !_previous.TryGetValue(key, out value!)) return false;
        Set(key, value);
        return true;
    }

    internal void Set(TKey key, TValue value) {
        if (_current == null) {
            _current = new Dictionary<TKey, TValue>(_initialSize, _comparer);
        } else if (_current.Count >= _limit) {
            Dictionary<TKey, TValue> emptied = _previous ?? new Dictionary<TKey, TValue>(_limit, _comparer);
            emptied.Clear();
            _previous = _current;
            _current = emptied;
        } else if (!_fullSize && _current.Count >= _initialSize && !_current.ContainsKey(key)) {
            var full = new Dictionary<TKey, TValue>(_limit, _comparer);
            foreach (KeyValuePair<TKey, TValue> entry in _current) full.Add(entry.Key, entry.Value);
            _current = full;
            _fullSize = true;
        }
        _current[key] = value;
    }

    internal void Clear() {
        _current?.Clear();
        _previous?.Clear();
    }
}
