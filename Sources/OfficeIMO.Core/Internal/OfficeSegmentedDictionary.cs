using System.Collections;

namespace OfficeIMO.Core.Internal;

/// <summary>
/// An append-only map for the per-node and per-text tables of one operation, enumerated in insertion order.
/// Entries live in fixed segments, so a large document needs no large-object arrays. Those are only
/// reclaimed by full collections, and growing one of them copies every entry.
/// </summary>
internal sealed class OfficeSegmentedDictionary<TKey, TValue> : IReadOnlyDictionary<TKey, TValue> where TKey : notnull {
    private const int SegmentBits = 9;
    private const int SegmentSize = 1 << SegmentBits;
    private const int FirstSegmentSize = 16;
    private const int BucketSegmentBits = 13;
    private const int BucketSegmentSize = 1 << BucketSegmentBits;

    private readonly IEqualityComparer<TKey> _comparer;
    private Entry[][] _segments = Array.Empty<Entry[]>();
    // One-based entry numbers, so a new bucket array is already empty.
    private int[][] _buckets = Array.Empty<int[]>();
    private int _bucketMask = -1;

    internal OfficeSegmentedDictionary(IEqualityComparer<TKey>? comparer = null) => _comparer = comparer ?? EqualityComparer<TKey>.Default;

    public int Count { get; private set; }

    public IEnumerable<TKey> Keys {
        get { foreach (KeyValuePair<TKey, TValue> entry in this) yield return entry.Key; }
    }

    public IEnumerable<TValue> Values {
        get { foreach (KeyValuePair<TKey, TValue> entry in this) yield return entry.Value; }
    }

    public TValue this[TKey key] {
        get => TryGetValue(key, out TValue? value) ? value! : throw new KeyNotFoundException();
        set {
            int hash = _comparer.GetHashCode(key);
            int index = Find(key, hash);
            if (index >= 0) _segments[index >> SegmentBits][index & (SegmentSize - 1)].Value = value;
            else Append(key, hash, value);
        }
    }

    internal void Add(TKey key, TValue value) {
        int hash = _comparer.GetHashCode(key);
        if (Find(key, hash) >= 0) throw new ArgumentException("The key is already present.", nameof(key));
        Append(key, hash, value);
    }

    public bool ContainsKey(TKey key) => Find(key, _comparer.GetHashCode(key)) >= 0;

    public bool TryGetValue(TKey key,
#if NETCOREAPP3_0_OR_GREATER
        [System.Diagnostics.CodeAnalysis.MaybeNullWhen(false)]
#endif
        out TValue value) {
        int index = Find(key, _comparer.GetHashCode(key));
        if (index < 0) {
            value = default!;
            return false;
        }
        value = _segments[index >> SegmentBits][index & (SegmentSize - 1)].Value;
        return true;
    }

    internal void Clear() {
        _segments = Array.Empty<Entry[]>();
        _buckets = Array.Empty<int[]>();
        _bucketMask = -1;
        Count = 0;
    }

    public IEnumerator<KeyValuePair<TKey, TValue>> GetEnumerator() {
        for (int index = 0; index < Count; index++) {
            Entry entry = _segments[index >> SegmentBits][index & (SegmentSize - 1)];
            yield return new KeyValuePair<TKey, TValue>(entry.Key, entry.Value);
        }
    }

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    private int Find(TKey key, int hash) {
        if (_bucketMask < 0) return -1;
        int bucket = Spread(hash) & _bucketMask;
        int number = _buckets[bucket >> BucketSegmentBits][bucket & (BucketSegmentSize - 1)];
        while (number > 0) {
            int index = number - 1;
            ref Entry entry = ref _segments[index >> SegmentBits][index & (SegmentSize - 1)];
            if (entry.Hash == hash && _comparer.Equals(entry.Key, key)) return index;
            number = entry.Next;
        }
        return -1;
    }

    private void Append(TKey key, int hash, TValue value) {
        int index = Count;
        int segment = index >> SegmentBits;
        int offset = index & (SegmentSize - 1);
        if (segment == _segments.Length) {
            Array.Resize(ref _segments, segment + 1);
            _segments[segment] = new Entry[segment == 0 ? FirstSegmentSize : SegmentSize];
        } else if (offset == _segments[segment].Length) {
            Array.Resize(ref _segments[segment], offset * 2);
        }
        if (index > _bucketMask) GrowBuckets();
        ref Entry entry = ref _segments[segment][offset];
        entry.Key = key;
        entry.Hash = hash;
        entry.Value = value;
        Count = index + 1;
        Link(ref entry, index);
    }

    private void GrowBuckets() {
        int size = _bucketMask < 0 ? FirstSegmentSize : (_bucketMask + 1) * 2;
        var buckets = new int[(size + BucketSegmentSize - 1) >> BucketSegmentBits][];
        for (int index = 0; index < buckets.Length; index++) buckets[index] = new int[Math.Min(size, BucketSegmentSize)];
        _buckets = buckets;
        _bucketMask = size - 1;
        for (int index = 0; index < Count; index++) Link(ref _segments[index >> SegmentBits][index & (SegmentSize - 1)], index);
    }

    private void Link(ref Entry entry, int index) {
        int bucket = Spread(entry.Hash) & _bucketMask;
        ref int head = ref _buckets[bucket >> BucketSegmentBits][bucket & (BucketSegmentSize - 1)];
        entry.Next = head;
        head = index + 1;
    }

    // Buckets are chosen by the low bits, which some hash codes leave alike.
    private static int Spread(int hash) => hash ^ (hash >>> 16) ^ (hash >>> 7);

    private struct Entry {
        internal TKey Key;
        internal TValue Value;
        internal int Hash;
        internal int Next;
    }
}
