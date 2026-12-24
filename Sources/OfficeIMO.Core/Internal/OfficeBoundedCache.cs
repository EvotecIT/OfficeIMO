using System.Collections.Concurrent;

namespace OfficeIMO.Drawing;

/// <summary>
/// A thread-safe memo with an approximate entry limit. <see cref="ConcurrentDictionary{TKey,TValue}.Count"/>
/// takes every bucket lock, so the limit is tracked with its own counter instead.
/// </summary>
internal sealed class OfficeBoundedCache<TKey, TValue> where TKey : notnull {
    // Each lock allows only its share of the buckets, so the default of one lock per processor makes a
    // small memo grow, and copy its entries, many times on a large machine. Reads take no lock.
    private const int ConcurrentWriters = 4;
    private const int InitialCapacity = 31;

    private readonly ConcurrentDictionary<TKey, TValue> _items;
    private readonly int _limit;
    private int _count;

    internal OfficeBoundedCache(int limit, IEqualityComparer<TKey>? comparer = null) {
        _limit = limit;
        _items = new ConcurrentDictionary<TKey, TValue>(ConcurrentWriters, InitialCapacity, comparer ?? EqualityComparer<TKey>.Default);
    }

    internal bool IsFull => Volatile.Read(ref _count) >= _limit;

    internal bool TryGetValue(TKey key, out TValue value) => _items.TryGetValue(key, out value!);

    internal void TryAdd(TKey key, TValue value) {
        if (IsFull) return;
        if (_items.TryAdd(key, value)) Interlocked.Increment(ref _count);
    }
}
